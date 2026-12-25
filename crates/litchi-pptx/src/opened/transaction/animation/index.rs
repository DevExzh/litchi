//! Ranges in the physical timing fragment, in document order. The semantic
//! reader provides values. A range never owns or reserializes its contents.
use super::super::picture::unqualified_value;
use super::tags::{self, Kind, Markup};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use std::ops::Range;

// Only materialize the public error at the transaction boundary. Most
// queries below return just a node index or a structural refusal.
pub(super) type Plan<T> = Result<T, Issue>;
pub(super) enum Issue {
    Structure,
    Trigger,
    Native(Box<crate::Error>),
    Effect,
    Duration,
    Delay,
}

impl Issue {
    #[cold]
    pub(super) fn error(self) -> crate::Error {
        let (key, reason) = match self {
            Self::Structure => return super::unsupported(),
            Self::Trigger => (
                "trigger",
                "the trigger cannot replace custom timing groups or conditions",
            ),
            Self::Native(error) => return *error,
            Self::Effect => (
                "effect",
                "the replacement preset cannot preserve this behavior",
            ),
            Self::Duration => ("duration", "the effect uses independent behavior durations"),
            Self::Delay => ("delay", "the effect uses a custom start condition"),
        };
        crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            key,
            reason,
        )
    }
}

impl From<crate::Error> for Issue {
    #[cold]
    fn from(e: crate::Error) -> Self {
        Self::Native(Box::new(e))
    }
}

pub(super) type Edits = Vec<(Range<usize>, Vec<u8>)>;

#[derive(Clone, Copy, Default)]
pub(super) struct Tag<'a> {
    pub(super) name: &'a [u8],
    pub(super) lo: usize,
    pub(super) head: usize,
    pub(super) tail: usize,
    pub(super) end: usize,
    pub(super) parent: usize,
    pub(super) next: usize,
}
impl Tag<'_> {
    pub(super) fn range(self) -> Range<usize> {
        self.lo..self.end
    }
    pub(super) fn body(self) -> Range<usize> {
        self.head..self.tail
    }
}

pub(super) struct Index<'a> {
    pub(super) xml: &'a [u8],
    pub(super) tags: Vec<Tag<'a>>,
    pub(super) effects: Vec<usize>,
    /// The `p:audio` and `p:video` elements.
    pub(super) media: Vec<usize>,
    pub(super) main: usize,
    pub(super) root: usize,
    pub(super) max_id: u32,
    /// Whether a condition refers to a time node.
    pub(super) references: bool,
}

impl<'a> Index<'a> {
    #[inline(never)]
    pub(super) fn tag(&self, i: usize) -> &Tag<'a> {
        &self.tags[i]
    }

    pub(super) fn read(xml: &'a [u8]) -> Plan<Self> {
        let mut ix = Self {
            xml,
            tags: Vec::with_capacity(xml.len() / 32 + 1),
            effects: Vec::new(),
            media: Vec::new(),
            main: 0,
            root: 0,
            max_id: 0,
            references: false,
        };
        ix.tags.push(Tag::default());
        let mut parent = 0;
        let mut ids = Vec::new();
        let mut references = Vec::new();
        let mut at = 0;
        while let Some(Markup { kind, name, range }) = tags::next(xml, at)? {
            at = range.end;
            if matches!(kind, Kind::End) {
                let next = ix.tags.len();
                let tag = &mut ix.tags[parent];
                if parent == 0 || tag.name != name {
                    return Err(Issue::Structure);
                }
                tag.tail = range.start;
                tag.end = range.end;
                tag.next = next;
                parent = tag.parent;
                continue;
            }
            let i = ix.tags.len();
            ix.tags.push(Tag {
                name,
                lo: range.start,
                head: range.end,
                tail: range.end,
                end: range.end,
                parent,
                next: i + 1,
            });
            if matches!(name, b"p:video" | b"p:audio") {
                ix.media.push(i);
            } else if name == b"p:tn" {
                references.push(number(ix.attr(i, b"val").ok_or(Issue::Structure)?)?);
            } else if name == b"p:cTn" {
                let tag = &xml[range];
                let [id, node, preset] = tags::values(tag, [b"id", b"nodeType", b"presetID"]);
                if let Some(id) = id {
                    let id = number(id)?;
                    ids.push(id);
                    ix.max_id = ix.max_id.max(id);
                }
                match node {
                    Some(b"mainSeq") if ix.main == 0 => ix.main = i,
                    Some(b"tmRoot") if ix.root == 0 => ix.root = i,
                    Some(b"tmRoot" | b"mainSeq") => return Err(Issue::Structure),
                    _ => {},
                }
                if preset.is_some() {
                    ix.effects.push(i);
                }
            }
            if matches!(kind, Kind::Start) {
                parent = i;
            }
        }
        ids.sort_unstable();
        if ids.windows(2).any(|pair| pair[0] == pair[1])
            || references.iter().any(|k| ids.binary_search(k).is_err())
            || ix.tags.get(1).is_none_or(|t| t.name != b"p:timing")
            || parent != 0
        {
            return Err(Issue::Structure);
        }
        ix.references = !references.is_empty();
        Ok(ix)
    }

    // Trigger edits replace only the two levels of parallel groups.
    // Do not discard extensions, media, custom conditions or attributes.
    pub(super) fn check_wrappers(&self, range: Range<usize>) -> Plan<()> {
        for i in range {
            let t = self.tag(i);
            let keys: &[u8] = match t.name {
                b"p:par" | b"p:childTnLst" | b"p:stCondLst" => b"",
                // Older versions of PowerPoint label the two levels.
                b"p:cTn" => b"id fill nodeType",
                b"p:cond" if matches!(self.attr(i, b"evt"), None | Some(b"onBegin")) => {
                    b"delay evt"
                },
                b"p:tn" => b"val",
                _ => return Err(Issue::Structure),
            };
            self.check_attributes(t, keys)?;
        }
        Ok(())
    }

    // A new preset replaces its old playback primitives. An extension in a
    // primitive cannot be moved to the new behavior without its semantics.
    pub(super) fn check_behaviors(&self, list: usize) -> Plan<()> {
        static TAGS: &[u8] = b"p:set p:anim p:animScale p:animRot p:animEffect p:animMotion p:cBhvr p:cTn p:stCondLst p:cond p:tgtEl p:spTgt p:txEl p:pRg p:attrNameLst p:attrName p:to p:by p:from p:tavLst p:tav p:val p:strVal p:fltVal";
        static KEYS: &[u8] = b"id dur fill delay val tm x y by additive calcmode valueType transition filter origin path pathEditMode spid st end";
        for t in &self.tags[list + 1..self.tags[list].next] {
            if !has(TAGS, t.name) {
                return Err(Issue::Structure);
            }
            self.check_attributes(t, KEYS)?;
        }
        Ok(())
    }

    fn check_attributes(&self, t: &Tag<'_>, keys: &[u8]) -> Plan<()> {
        let mut reader = quick_xml::Reader::from_reader(&self.xml[t.lo..t.head]);
        let (Event::Start(tag) | Event::Empty(tag)) =
            reader.read_event().map_err(|_| Issue::Structure)?
        else {
            return Err(Issue::Structure);
        };
        if tag
            .checked_attributes()
            .any(|a| !a.is_ok_and(|a| has(keys, a.key.as_ref())))
        {
            return Err(Issue::Structure);
        }
        Ok(())
    }

    pub(super) fn attr(&self, i: usize, key: &[u8]) -> Option<&'a [u8]> {
        let t = self.tag(i);
        let tag = &self.xml[t.lo..t.head];
        Some(&tag[unqualified_value(tag, key)?])
    }

    #[inline(never)]
    pub(super) fn set_number(&self, edits: &mut Edits, i: usize, key: &str, value: u32) {
        self.set(edits, i, key, value.to_string());
    }

    pub(super) fn set(&self, edits: &mut Edits, i: usize, key: &str, value: String) {
        let t = self.tag(i);
        let tag = &self.xml[t.lo..t.head];
        if let Some(r) = unqualified_value(tag, key.as_bytes()) {
            if tag[r.clone()] != *value.as_bytes() {
                edits.push((t.lo + r.start..t.lo + r.end, value.into_bytes()));
            }
        } else {
            let pos = t.head - if tag.ends_with(b"/>") { 2 } else { 1 };
            edits.push((pos..pos, format!(r#" {key}="{value}""#).into_bytes()));
        }
    }

    pub(super) fn children(&self, i: usize) -> impl Iterator<Item = usize> + '_ {
        let mut child = i + 1;
        std::iter::from_fn(move || {
            if child >= self.tags[i].next {
                return None;
            }
            let n = child;
            child = self.tags[n].next;
            Some(n)
        })
    }

    pub(super) fn child(&self, i: usize, name: &[u8]) -> Plan<usize> {
        let mut found = self.children(i).filter(|&n| self.tags[n].name == name);
        let first = found.next().ok_or(Issue::Structure)?;
        if found.next().is_some() {
            return Err(Issue::Structure);
        }
        Ok(first)
    }

    pub(super) fn ancestor(&self, mut i: usize, levels: usize) -> usize {
        for _ in 0..levels {
            i = self.tags[i].parent;
        }
        i
    }

    pub(super) fn in_main(&self, i: usize) -> bool {
        self.main != 0 && i > self.main && i < self.tags[self.main].next
    }

    pub(super) fn condition(&self, ctn: usize) -> Plan<usize> {
        let list = self.child(ctn, b"p:stCondLst")?;
        let cond = self.child(list, b"p:cond")?;
        if self.attr(cond, b"evt").is_some() {
            return Err(Issue::Structure);
        }
        Ok(cond)
    }

    pub(super) fn append(&self, edits: &mut Edits, i: usize, mut value: String) -> Plan<()> {
        let tag = self.tag(i);
        if self.xml[tag.lo..tag.head].ends_with(b"/>") {
            let name = std::str::from_utf8(tag.name).map_err(|_| Issue::Structure)?;
            value = format!(">{value}</{name}>");
            edits.push((tag.head - 2..tag.head, value.into_bytes()));
        } else {
            edits.push((tag.tail..tag.tail, value.into_bytes()));
        }
        Ok(())
    }
}

#[inline(never)]
fn has(names: &[u8], name: &[u8]) -> bool {
    names.split(|b| *b == b' ').any(|s| s == name)
}

pub(super) fn number(s: &[u8]) -> Plan<u32> {
    std::str::from_utf8(s)
        .ok()
        .and_then(|s| s.parse().ok())
        .ok_or(Issue::Structure)
}
