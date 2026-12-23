//! Numbered paragraphs and shared automatic list styles.
use super::{
    Body, Kind, Node, NodeId, Ns, Result, Splice, StyleAllocator, invalid, layout, rewrite_tag, xml,
};
use crate::body::{Numbering, parts::ListLevelKind};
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
    // Only a following sibling can consume a pending ordinal.
    following: std::collections::HashMap<NodeId, Numbering>,
    append: Option<Numbering>,
}

impl Lists {
    pub(super) fn break_sequence(&mut self) {
        self.append = Some(Numbering::None);
    }

    fn remember(&mut self, target: Option<Node<'_>>, n: Numbering) {
        if let Some(node) = target {
            let data = node.body().data(node.id());
            if data.next_sibling != super::super::NONE {
                self.following.insert(NodeId(data.next_sibling), n);
                return;
            }
            if data.parent != NodeId::BODY.0 {
                return;
            }
        }
        self.append = Some(n);
    }
}

impl super::NodeEdit {
    pub(super) fn merge_paragraph(
        &mut self,
        props: &super::ParagraphPropertyUpdate,
        label: Option<Box<str>>,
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

impl StyleAllocator {
    // Resolve the ordinal while the originating batch item is still known.
    pub(super) fn stage_numbering(
        &mut self,
        node: Node<'_>,
        numbering: Option<Numbering>,
    ) -> Result<Option<Box<str>>> {
        let Some(n) = numbering else {
            return Ok(None);
        };
        check(node, n)?;
        let label = self.label(node.body(), Some(node), n)?;
        Ok(Some(label.into_boxed_str()))
    }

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
            while let Some(style) = parts.list_style(&name) {
                if (1..=9).all(|i| {
                    style.level(i).is_some_and(|level| {
                        if bullet {
                            level.kind() == ListLevelKind::Bullet
                                && level.bullet_char().as_deref() == Some("•")
                        } else {
                            level.kind() == ListLevelKind::Number
                                && level.num_format().as_deref() == Some("1")
                                && level.suffix().as_deref() == Some(".")
                        }
                    })
                }) {
                    *slot = Some(name);
                    return Ok(slot.as_deref().unwrap_or_default());
                }
                name.push('_');
            }
            let p = body.prefixes();
            let t = p.prefix(Ns::Text);
            let s = p.prefix(Ns::Style);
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
            self.definitions.push(def);
            *slot = Some(name);
        }
        Ok(slot.as_deref().unwrap_or_default())
    }

    pub(super) fn label(
        &mut self,
        body: Body<'_>,
        target: Option<Node<'_>>,
        numbering: Numbering,
    ) -> Result<String> {
        let (bullet, level, start) = match numbering {
            Numbering::None => {
                self.lists.remember(target, Numbering::None);
                return Ok(String::new());
            },
            Numbering::Bullet(level) => (true, level, None),
            Numbering::Ordered(level, start) => (false, level, start),
        };
        let mut value = start.unwrap_or(1);
        if !bullet && start.is_none() {
            let prior = match target {
                Some(node) => self.lists.following.remove(&node.id()),
                None => self.lists.append,
            }
            .or_else(|| super::super::numbering::preceding(body, target));
            if let Some(Numbering::Ordered(depth, Some(n))) = prior
                && depth == level
            {
                if n == 32767 {
                    return Err(invalid("list numbering exceeds 32767"));
                }
                value = n + 1;
            }
        }
        self.lists.remember(
            target,
            if bullet {
                numbering
            } else {
                Numbering::Ordered(level, Some(value))
            },
        );
        let p = body.prefixes();
        let t = p.prefix(Ns::Text);
        let name = self.list_name(body, bullet)?;
        let fresh;
        let tag = if let Some(w) = target.and_then(Node::wrapper) {
            &body.content()[w.start as usize..w.open_end as usize]
        } else {
            fresh = format!("<{t}:numbered-paragraph>");
            &fresh
        };
        Ok(rewrite_tag(
            tag,
            p,
            &[
                (Ns::Text, "list-id", Some(name.to_owned())),
                (Ns::Text, "level", Some((level + 1).to_string())),
                (Ns::Text, "style-name", Some(name.to_owned())),
                (
                    Ns::Text,
                    "continue-numbering",
                    Some(start.is_none().to_string()),
                ),
                (Ns::Text, "start-value", Some(value.to_string())),
            ],
        ))
    }
}

fn check(node: Node<'_>, numbering: Numbering) -> Result<()> {
    if node.parent().is_some_and(|p| p.kind() == Kind::ListItem) {
        return Err(invalid(
            "a structured list item owns its paragraphs' numbering",
        ));
    }
    if let Some(w) = node.wrapper() {
        let source = node.body().content();
        if numbering == Numbering::None
            && xml::attributes(&source[w.start as usize..w.open_end as usize]).any(|(k, _)| {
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
            })
        {
            return Err(invalid(
                "clearing the numbered paragraph would discard additional attributes",
            ));
        }
        if !source[w.open_end as usize..node.range().start]
            .trim()
            .is_empty()
            || !source[node.range().end..w.close as usize].trim().is_empty()
        {
            return Err(invalid("the numbered paragraph has additional content"));
        }
    }
    Ok(())
}

pub(super) fn wrap(
    target: Node<'_>,
    label: &str,
    splices: &mut Vec<Splice>,
    first: usize,
) -> Result<()> {
    let range = target.range();
    let source = target.body().content();
    if let Some(w) = target.wrapper() {
        splices.push(Splice {
            range: w.start as usize..w.open_end as usize,
            start_tag: !label.is_empty(),
            bytes: label.to_owned(),
        });
        if label.is_empty() {
            splices.push(Splice {
                range: w.close as usize..w.end as usize,
                start_tag: false,
                bytes: String::new(),
            });
        }
    } else if !label.is_empty() {
        let mut bytes = label.to_owned();
        let mut cursor = range.start;
        for change in splices.drain(first..) {
            bytes.push_str(
                source
                    .get(cursor..change.range.start)
                    .ok_or_else(|| invalid("overlapping paragraph edits"))?,
            );
            bytes.push_str(&change.bytes);
            cursor = change.range.end;
        }
        bytes.push_str(&source[cursor..range.end]);
        let _ = write!(
            bytes,
            "</{}:numbered-paragraph>",
            target.body().prefixes().prefix(Ns::Text)
        );
        splices.push(Splice {
            range,
            bytes,
            start_tag: false,
        });
    }
    Ok(())
}
