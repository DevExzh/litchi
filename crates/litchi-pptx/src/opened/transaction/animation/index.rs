//! Ranges in the physical timing fragment, in document order. The semantic
//! reader provides values. A range never owns or reserializes its contents.
use super::super::picture::unqualified_attribute;
use super::{Result, unsupported};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use std::collections::HashSet;
use std::ops::Range;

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
    pub(super) main: usize,
    pub(super) root: usize,
    pub(super) max_id: u32,
}

impl<'a> Index<'a> {
    pub(super) fn read(xml: &'a [u8]) -> Result<Self> {
        let mut reader = quick_xml::Reader::from_reader(xml);
        let mut ix = Self {
            xml,
            tags: vec![Tag::default()],
            effects: Vec::new(),
            main: 0,
            root: 0,
            max_id: 0,
        };
        let mut parent = 0;
        let mut ids = HashSet::new();
        loop {
            let lo = reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| unsupported())?;
            let head = reader.buffer_position() as usize;
            match event {
                Event::Start(ref tag) | Event::Empty(ref tag) => {
                    let i = ix.tags.len();
                    let name = &xml[lo + 1..lo + 1 + tag.name().as_ref().len()];
                    ix.tags.push(Tag {
                        name,
                        lo,
                        head,
                        tail: head,
                        end: head,
                        parent,
                        next: i + 1,
                    });
                    if name == b"p:cTn" {
                        if let Some(id) = ix.attr(i, b"id") {
                            let id = number(id)?;
                            if !ids.insert(id) {
                                return Err(unsupported());
                            }
                            ix.max_id = ix.max_id.max(id);
                        }
                        match ix.attr(i, b"nodeType") {
                            Some(b"mainSeq") if ix.main == 0 => ix.main = i,
                            Some(b"tmRoot") if ix.root == 0 => ix.root = i,
                            Some(b"tmRoot" | b"mainSeq") => return Err(unsupported()),
                            _ => {},
                        }
                        if ix.attr(i, b"presetID").is_some() {
                            ix.effects.push(i);
                        }
                    }
                    if matches!(event, Event::Start(_)) {
                        parent = i;
                    }
                },
                Event::End(_) => {
                    let next = ix.tags.len();
                    let tag = &mut ix.tags[parent];
                    tag.tail = lo;
                    tag.end = head;
                    tag.next = next;
                    parent = tag.parent;
                },
                Event::Eof => break,
                _ => {},
            }
        }
        if ix.tags.get(1).is_none_or(|t| t.name != b"p:timing") || parent != 0 {
            return Err(unsupported());
        }
        Ok(ix)
    }

    // Trigger edits replace only the two levels of parallel groups.
    // Do not discard extensions, media, custom conditions or attributes.
    pub(super) fn check_wrappers(&self, range: Range<usize>) -> Result<()> {
        for i in range {
            let t = self.tags[i];
            let keys: &[&[u8]] = match t.name {
                b"p:par" | b"p:childTnLst" | b"p:stCondLst" => &[],
                b"p:cTn" => &[b"id", b"fill"],
                b"p:cond" if matches!(self.attr(i, b"evt"), None | Some(b"onBegin")) => {
                    &[b"delay", b"evt"]
                },
                b"p:tn" => &[b"val"],
                _ => return Err(unsupported()),
            };
            self.check_attributes(t, keys)?;
        }
        Ok(())
    }

    // A new preset replaces its old playback primitives. An extension in a
    // primitive cannot be moved to the new behavior without its semantics.
    pub(super) fn check_behaviors(&self, list: usize) -> Result<()> {
        static TAGS: &[&[u8]] = &[
            b"p:set",
            b"p:anim",
            b"p:animScale",
            b"p:animRot",
            b"p:animEffect",
            b"p:animMotion",
            b"p:cBhvr",
            b"p:cTn",
            b"p:stCondLst",
            b"p:cond",
            b"p:tgtEl",
            b"p:spTgt",
            b"p:txEl",
            b"p:pRg",
            b"p:attrNameLst",
            b"p:attrName",
            b"p:to",
            b"p:by",
            b"p:from",
            b"p:tavLst",
            b"p:tav",
            b"p:val",
            b"p:strVal",
            b"p:fltVal",
        ];
        static KEYS: &[&[u8]] = &[
            b"id",
            b"dur",
            b"fill",
            b"delay",
            b"val",
            b"tm",
            b"x",
            b"y",
            b"by",
            b"additive",
            b"calcmode",
            b"valueType",
            b"transition",
            b"filter",
            b"origin",
            b"path",
            b"pathEditMode",
            b"spid",
            b"st",
            b"end",
        ];
        for &t in &self.tags[list + 1..self.tags[list].next] {
            if !TAGS.contains(&t.name) {
                return Err(unsupported());
            }
            self.check_attributes(t, KEYS)?;
        }
        Ok(())
    }

    fn check_attributes(&self, t: Tag<'_>, keys: &[&[u8]]) -> Result<()> {
        let mut reader = quick_xml::Reader::from_reader(&self.xml[t.lo..t.head]);
        let (Event::Start(tag) | Event::Empty(tag)) =
            reader.read_event().map_err(|_| unsupported())?
        else {
            return Err(unsupported());
        };
        if tag
            .checked_attributes()
            .any(|a| !a.is_ok_and(|a| keys.contains(&a.key.as_ref())))
        {
            return Err(unsupported());
        }
        Ok(())
    }

    pub(super) fn attr(&self, i: usize, key: &[u8]) -> Option<&'a [u8]> {
        let t = self.tags[i];
        let tag = &self.xml[t.lo..t.head];
        let (r, _, _) = unqualified_attribute(tag, key)?;
        Some(&tag[r])
    }

    pub(super) fn set(&self, edits: &mut Edits, i: usize, key: &str, value: String) {
        let t = self.tags[i];
        let tag = &self.xml[t.lo..t.head];
        if let Some((r, _, _)) = unqualified_attribute(tag, key.as_bytes()) {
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

    pub(super) fn child(&self, i: usize, name: &[u8]) -> Result<usize> {
        let mut found = self.children(i).filter(|&n| self.tags[n].name == name);
        let first = found.next().ok_or_else(unsupported)?;
        if found.next().is_some() {
            return Err(unsupported());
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

    pub(super) fn condition(&self, ctn: usize) -> Result<usize> {
        let list = self.child(ctn, b"p:stCondLst")?;
        let cond = self.child(list, b"p:cond")?;
        if self.attr(cond, b"evt").is_some() {
            return Err(unsupported());
        }
        Ok(cond)
    }

    pub(super) fn append(&self, edits: &mut Edits, i: usize, mut value: String) -> Result<()> {
        let tag = self.tags[i];
        if self.xml[tag.lo..tag.head].ends_with(b"/>") {
            let name = std::str::from_utf8(tag.name).map_err(|_| unsupported())?;
            value = format!(">{value}</{name}>");
            edits.push((tag.head - 2..tag.head, value.into_bytes()));
        } else {
            edits.push((tag.tail..tag.tail, value.into_bytes()));
        }
        Ok(())
    }
}

pub(super) fn number(s: &[u8]) -> Result<u32> {
    std::str::from_utf8(s)
        .ok()
        .and_then(|s| s.parse().ok())
        .ok_or_else(unsupported)
}
