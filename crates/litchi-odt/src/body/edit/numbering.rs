//! Numbered paragraphs and shared automatic list styles.
use super::{Body, Kind, Node, NodeId, Ns, Result, Splice, StyleAllocator, invalid, layout, xml};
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
}

impl Lists {
    pub(super) fn break_sequence(&mut self) {
        self.append = [Some(0); 2];
    }
}
#[derive(Clone, Debug, Default)]
pub(super) struct Label {
    pub(super) open: String,
    group: u32,
    bullet: bool,
    nested: bool,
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
    ) -> Result<Option<Box<Label>>> {
        let Some(n) = numbering else {
            return Ok(None);
        };
        if !node.can_edit_numbering() {
            return Err(invalid("the list contains markup outside this paragraph"));
        }
        let label = self.label(node.body(), Some(node), n)?;
        Ok(Some(Box::new(label)))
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
            let t = p.prefix(Ns::Text);
            let s = p.prefix(Ns::Style);
            loop {
                let mut def = format!("<{t}:list-style {s}:name=\"{name}\">");
                layout::declare(&mut def, p);
                let kind = if bullet { "bullet" } else { "number" };
                for i in 1..=9 {
                    let _ = write!(def, "<{t}:list-level-style-{kind} {t}:level=\"{i}\"");
                    if bullet {
                        let _ = write!(def, " {t}:bullet-char=\"•\"");
                    } else {
                        let _ = write!(def, " {s}:num-format=\"1\" {s}:num-suffix=\".\"");
                    }
                    let _ = write!(
                        def,
                        "><{s}:list-level-properties {t}:space-before=\"{}pt\" {t}:min-label-width=\"18pt\"/></{t}:list-level-style-{kind}>",
                        (i - 1) * 18
                    );
                }
                let _ = write!(def, "</{t}:list-style>");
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
    ) -> Result<Label> {
        let (bullet, level, start) = match numbering {
            Numbering::None => {
                return Ok(Label::default());
            },
            Numbering::Bullet(level) => (true, level, None),
            Numbering::Ordered(level, start) => (false, level, start),
        };
        let kind = usize::from(bullet);
        let mut group = match target {
            Some(node) => node
                .wrapper()
                .filter(|w| w.group != 0 && w.bullet == bullet)
                .map(|w| w.group)
                .or_else(|| self.nearest(node.previous_block(), bullet, false)),
            None => self.styles.lists.append[kind].or_else(|| {
                self.nearest(
                    body.node(NodeId(body.data(NodeId::BODY).last_child)),
                    bullet,
                    true,
                )
            }),
        }
        .unwrap_or_default();
        let lists = &mut self.styles.lists;
        let t = body.prefixes().prefix(Ns::Text);
        let mut out = String::new();
        if group == 0 {
            // An empty list carries the identity independently of the first
            // item, so moving or deleting that item leaves a valid reference.
            if lists.last_id == 0 {
                lists.last_id = body
                    .content()
                    .split("litchiList")
                    .skip(1)
                    .filter_map(|s| s.split(['"', '\'']).next()?.parse::<u32>().ok())
                    .max()
                    .unwrap_or_default();
                if lists.last_id != 0
                    && target.is_some_and(|n| {
                        body.content()[..n.block_range().start].ends_with(&format!(
                            "<{t}:list xml:id=\"litchiList{}\"/>",
                            lists.last_id
                        ))
                    })
                    && !body
                        .tree()
                        .numbered
                        .iter()
                        .any(|w| w.group == lists.last_id)
                {
                    group = lists.last_id;
                }
            }
            if group == 0 {
                group = lists
                    .last_id
                    .checked_add(1)
                    .ok_or_else(|| invalid("ODT list identifiers exhausted"))?;
                lists.last_id = group;
                let _ = write!(out, "<{t}:list xml:id=\"litchiList{group}\"/>");
            }
        }
        if target.is_none() {
            lists.append[kind] = Some(group);
            if bullet && level == 0 {
                lists.append[0] = Some(0);
            }
        }
        let name = self.styles.list_name(body, bullet)?;
        open(&mut out, t, name, group, level, start);
        Ok(Label {
            open: out,
            group,
            bullet,
            nested: level > 0,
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
                (label.group, label.bullet, label.nested)
            } else {
                let w = n.wrapper()?;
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

    // A moved item must not precede its anchor or lose it when the old
    // parent is removed. Move only our empty tag, retaining its exact bytes.
    #[inline(never)]
    pub(super) fn move_anchor(&mut self, node: Node<'_>) -> Result<()> {
        let body = node.body();
        if let Some(w) = node.wrapper().filter(|w| w.group != 0)
            && let Some(id) = node.group_name(w)
            && let Some(start) =
                super::super::lookup(&body.tree().native_ids, &id).map(|n| n as usize)
            && start >= super::first_offset(body.root()).unwrap_or_default()
            && let Some(end) = xml::tag_end(body.content().as_bytes(), start)
            && body.content()[start..end].ends_with("/>")
            && !self.marker_removals.contains(&(start..end))
        {
            self.place(
                body,
                body.root(),
                super::Placement::Start,
                super::Fragment::Copy(start..end),
            )?;
            self.marker_removals.push(start..end);
        }
        Ok(())
    }
}

fn open(out: &mut String, t: &str, name: &str, group: u32, level: u8, start: Option<u16>) {
    let _ = write!(
        out,
        "<{t}:list {t}:style-name=\"{name}\" {t}:continue-list=\"litchiList{group}\">"
    );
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
                    p.prefix(Ns::Text),
                    &name,
                    w.group,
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
