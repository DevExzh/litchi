//! Numbered paragraphs and shared automatic list styles.
use super::{
    Body, Kind, Node, NodeId, Ns, Result, Splice, StyleAllocator, invalid, layout, list_ids, xml,
};
use crate::body::Numbering;
use std::fmt::Write;

impl Numbering {
    pub(in crate::body) fn validate(self) -> Result<()> {
        match self {
            Self::Bullet(0..=8) | Self::Ordered(0..=8, None | Some(0..=32767)) | Self::None => {
                Ok(())
            },
            _ => Err(invalid("invalid paragraph list level or start")),
        }
    }
}

#[derive(Default, Debug)]
pub(super) struct Lists {
    names: [Option<String>; 2],
    append: [Option<u32>; 2],
    last_id: u32,
    explicit: Option<(u32, u32)>,
}

impl Lists {
    pub(super) fn break_sequence(&mut self) {
        self.append = [Some(0); 2];
        self.explicit = None;
    }
}
#[derive(Clone, Debug, Default)]
pub(super) struct Label {
    pub(super) open: String,
    group: u32,
    bullet: bool,
    nested: bool,
    index: Option<u32>,
}

impl super::NodeEdit {
    pub(super) fn merge_paragraph(
        &mut self,
        props: &super::ParagraphPropertyUpdate,
        label: Option<Box<Label>>,
    ) {
        let paragraph = self.paragraph_properties.get_or_insert_default();
        paragraph.merge(props);
        if label.is_some() {
            self.numbering = label;
            paragraph.numbering = None;
            paragraph.list_index = None;
            if paragraph.is_empty() {
                self.paragraph_properties = None;
            }
        }
    }
}

impl super::BodyEdits {
    // Check the source while the originating batch item is still known.
    #[inline(never)]
    pub(super) fn stage_numbering(
        &mut self,
        node: Node<'_>,
        numbering: Option<Numbering>,
        index: Option<u32>,
    ) -> Result<Option<Box<Label>>> {
        let Some(n) = numbering else {
            return Ok(None);
        };
        if !node.can_edit_numbering() {
            return Err(invalid("the list contains markup outside this paragraph"));
        }
        let label = self.label(node.body(), Some(node), n, index)?;
        Ok(Some(Box::new(label)))
    }
}
impl Body<'_> {
    /// Whether adding generic paragraphs would reproduce this declaration.
    #[doc(hidden)]
    #[must_use]
    pub fn implicit_list(self, name: &str) -> bool {
        let bullet = match name.trim_end_matches('_') {
            "litchi_Bullet" => true,
            "litchi_Decimal" => false,
            _ => return false,
        };
        StyleAllocator::default()
            .list_name(self, bullet)
            .is_ok_and(|v| v == name)
    }
}

impl StyleAllocator {
    #[cold]
    fn list_name(&mut self, body: Body<'_>, bullet: bool) -> Result<&str> {
        let slot = &mut self.lists.names[usize::from(bullet)];
        if slot.is_none() {
            let parts = body
                .list_parts()
                .ok_or_else(|| invalid("cannot resolve ODT list styles"))?;
            let mut name = if bullet {
                "litchi_Bullet"
            } else {
                "litchi_Decimal"
            }
            .to_owned();
            let p = body.prefixes();
            loop {
                let mut def = super::levels::list_start(p, &name, None);
                let kind = if bullet {
                    "list-level-style-bullet"
                } else {
                    "list-level-style-number"
                };
                for i in 1..=9u16 {
                    p.tag(&mut def, "<", Ns::Text, kind, "");
                    super::push_attribute(&mut def, p, Ns::Text, "level", &i.to_string());
                    if bullet {
                        super::push_attribute(&mut def, p, Ns::Text, "bullet-char", "•");
                    } else {
                        super::push_attribute(&mut def, p, Ns::Style, "num-format", "1");
                        super::push_attribute(&mut def, p, Ns::Style, "num-suffix", ".");
                    }
                    p.tag(&mut def, "><", Ns::Style, "list-level-properties", "");
                    super::push_attribute(
                        &mut def,
                        p,
                        Ns::Text,
                        "space-before",
                        &format!("{}pt", (i - 1) * 18),
                    );
                    super::push_attribute(&mut def, p, Ns::Text, "min-label-width", "18pt");
                    p.tag(&mut def, "/></", Ns::Text, kind, ">");
                }
                p.tag(&mut def, "</", Ns::Text, "list-style", ">");
                match parts.list_style(&name) {
                    Some(existing) if existing.declaration() != def => name.push('_'),
                    None => {
                        self.definitions.push(def);
                        break;
                    },
                    _ => break,
                }
            }
            *slot = Some(name);
        }
        Ok(slot.as_deref().unwrap_or_default())
    }
}

impl super::BodyEdits {
    #[inline(never)]
    pub(super) fn label(
        &mut self,
        body: Body<'_>,
        target: Option<Node<'_>>,
        numbering: Numbering,
        index: Option<u32>,
    ) -> Result<Label> {
        let (bullet, level, start) = match numbering {
            Numbering::None => {
                return Ok(Label::default());
            },
            Numbering::Bullet(level) => (true, level, None),
            Numbering::Ordered(level, start) => (false, level, start),
        };
        let kind = usize::from(bullet);
        let explicit = index
            .map(|id| {
                body.explicit_list(id, level)
                    .filter(|(_, b)| *b == bullet)
                    .ok_or_else(|| invalid("missing ODT list level"))
            })
            .transpose()?;
        let mut group = if let Some(id) = index {
            let prior = match target {
                Some(n) if n.list_binding().is_some_and(|(_, i, _)| i == index) => Some(n),
                Some(n) => n.previous_block(),
                None => body.node(NodeId(body.data(NodeId::BODY).last_child)),
            };
            let last = self.styles.lists.explicit;
            if target.is_none()
                && let Some((old, group)) = last
            {
                (old == id).then_some(group)
            } else if target.is_none() && self.styles.lists.append.iter().any(Option::is_some) {
                None
            } else if let Some(label) = prior
                .and_then(|p| self.nodes.get(&p.id().0))
                .and_then(|e| e.numbering.as_deref())
            {
                (label.index == index).then_some(label.group)
            } else {
                prior
                    .filter(|n| n.list_binding().is_some_and(|(_, i, _)| i == index))
                    .and_then(|n| n.wrapper())
                    .map(|w| w.group)
            }
        } else {
            match target {
                Some(node) => node
                    .wrapper()
                    .filter(|w| {
                        w.group != 0
                            && w.bullet == bullet
                            && node.list_binding().is_none_or(|(_, id, _)| id.is_none())
                    })
                    .map(|w| w.group)
                    .or_else(|| self.nearest(node.previous_block(), bullet, !node.is_numbered())),
                None => self.styles.lists.append[kind].or_else(|| {
                    self.nearest(
                        body.node(NodeId(body.data(NodeId::BODY).last_child)),
                        bullet,
                        true,
                    )
                }),
            }
        }
        .unwrap_or_default();
        let lists = &mut self.styles.lists;
        let mut out = String::new();
        if group == 0 {
            if lists.last_id == 0 {
                lists.last_id = body
                    .content()
                    .split(['"', '\''])
                    .filter_map(super::super::numbering::group_id)
                    .max()
                    .unwrap_or_default();
            }
            group = lists
                .last_id
                .checked_add(1)
                .ok_or_else(|| invalid("ODT list identifiers exhausted"))?;
            lists.last_id = group;
        }
        if target.is_none() {
            lists.explicit = index.map(|id| (id, group));
            if index.is_some() {
                lists.append = [Some(0); 2];
            } else {
                lists.append[kind] = Some(group);
            }
            if bullet && level == 0 {
                lists.append[0] = Some(0);
            }
        }
        // Keep the form of an item that carries the identity of its list, so
        // that an equal label compiles to the bytes of the source.
        let first = target
            .and_then(|n| n.wrapper().filter(|w| w.group == group))
            .is_some_and(|w| w.is_first(body));
        let name = match &explicit {
            Some((name, _)) => name.as_str(),
            None => self.styles.list_name(body, bullet)?,
        };
        open(&mut out, body.prefixes(), name, group, first, level, start);
        Ok(Label {
            open: out,
            group,
            bullet,
            nested: level > 0,
            index,
        })
    }

    // Appending a new top-level list after a bullet starts a fresh
    // decimal sequence. An existing item keeps the list it belongs to.
    fn nearest(&self, mut at: Option<Node<'_>>, bullet: bool, append: bool) -> Option<u32> {
        while let Some(n) = at {
            let (group, kind, nested) = if let Some(label) = self
                .nodes
                .get(&n.id().0)
                .and_then(|e| e.numbering.as_deref())
            {
                if label.index.is_some() {
                    break;
                }
                (label.group, label.bullet, label.nested)
            } else {
                let w = n.wrapper()?;
                if n.list_binding().is_some_and(|v| v.1.is_some()) {
                    break;
                }
                (w.group, w.bullet, w.nested(n))
            };
            if group == 0 || kind == bullet {
                return Some(group);
            }
            if append && !bullet && !nested {
                break;
            }
            at = n.previous_block();
        }
        None
    }
}

fn open(
    out: &mut String,
    prefixes: &super::Prefixes,
    name: &str,
    group: u32,
    first: bool,
    level: u8,
    start: Option<u16>,
) {
    let t = prefixes.prefix(Ns::Text);
    let _ = write!(
        out,
        "<{t}:list {t}:style-name=\"{name}\" {}>",
        list_ids::identity(t, group, first)
    );
    layout::bind(out, prefixes, &[Ns::Text]);
    for _ in 0..level {
        let _ = write!(out, "<{t}:list-item><{t}:list>");
    }
    if let Some(n) = start {
        let _ = write!(out, "<{t}:list-item {t}:start-value=\"{n}\">");
    } else {
        let _ = write!(out, "<{t}:list-item>");
    }
}

pub(super) fn close(body: Body<'_>, label: &str) -> String {
    let t = body.prefixes().prefix(Ns::Text);
    let mut out = String::new();
    for _ in 0..(memchr::memchr_iter(b'<', label.as_bytes()).count() / 2) {
        let _ = write!(out, "</{t}:list-item></{t}:list>");
    }
    out
}

impl Node<'_> {
    /// Can the complete wrapper be replaced without losing source content?
    #[doc(hidden)]
    #[must_use]
    #[inline(never)]
    pub fn can_edit_numbering(self) -> bool {
        let node = self;
        if node
            .parent()
            .is_some_and(|p| matches!(p.kind(), Kind::ListItem | Kind::Annotation))
        {
            return false;
        }
        if let Some(w) = node.wrapper() {
            let source = node.body().content();
            if w.group != 0 {
                let head = &source[w.start as usize..node.range().start];
                let p = node.body().prefixes();
                let (level, start) = match node.numbering() {
                    Some(Numbering::Ordered(level, start)) => (level, start),
                    Some(Numbering::Bullet(level)) => (level, None),
                    _ => return false,
                };
                let name = xml::attribute(
                    &source[w.start as usize..w.open_end as usize],
                    p,
                    Ns::Text,
                    "style-name",
                )
                .unwrap_or_default();
                let mut expected = String::new();
                open(
                    &mut expected,
                    p,
                    &name,
                    w.group,
                    w.is_first(node.body()),
                    level,
                    start,
                );
                if head != expected
                    || source[node.range().end..w.end as usize] != close(node.body(), head)
                {
                    return false;
                }
                return true;
            }
            if xml::attributes(&source[w.start as usize..w.open_end as usize]).any(|(k, _)| {
                !matches!(
                    node.body().prefixes().resolve(k.as_bytes()),
                    Some((
                        Ns::Text,
                        b"style-name"
                            | b"list-id"
                            | b"level"
                            | b"continue-numbering"
                            | b"start-value"
                    ))
                )
            }) {
                return false;
            }
            if !source[w.open_end as usize..node.range().start]
                .trim()
                .is_empty()
                || !source[node.range().end..w.close as usize].trim().is_empty()
            {
                return false;
            }
        }
        true
    }
}

pub(super) fn wrap(target: Node<'_>, label: &str, splices: &mut Vec<Splice>, first: usize) {
    let range = target.range();
    if let Some(w) = target.wrapper() {
        splices.push(Splice {
            range: w.start as usize..range.start,
            start_tag: !label.is_empty(),
            bytes: label.to_owned(),
        });
        splices.push(Splice {
            range: range.end..w.end as usize,
            start_tag: false,
            bytes: close(target.body(), label),
        });
    } else if !label.is_empty() {
        // Keep the paragraph entirely source-owned. Joining adjacent label
        // boundaries avoids two insertions at a single source offset.
        if let Some(previous) = splices[..first].last_mut()
            && previous.range == (range.start..range.start)
            && previous.bytes.starts_with("</")
        {
            previous.bytes.push_str(label);
        } else {
            splices.push(Splice {
                range: range.start..range.start,
                bytes: label.to_owned(),
                start_tag: true,
            });
        }
        splices.push(Splice {
            range: range.end..range.end,
            bytes: close(target.body(), label),
            start_tag: false,
        });
    }
}
