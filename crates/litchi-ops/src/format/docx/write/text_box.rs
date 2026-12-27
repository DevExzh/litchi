//! The paragraph paths of a text box are local to its Word story.
use super::super::{shape::text_box, story::added_position, structure::new_paragraph};
use super::{
    Code, Commit, Docx, DocxEditor, Error, Kind, Node, Position, Props, Result, TargetKind,
    WorkEdit, admit_assignments, apply_story,
    element::{path_with, refusal},
    paragraph_runs, property_error,
};
use crate::NewNode;
use litchi_core::selector::Path;
use litchi_docx::document::{ElementPath, ElementStep};

pub(in super::super) fn inside(node: &Node<'_>) -> bool {
    matches!(node.address.steps(), [_, parent, _] if parent.kind == Kind::TextBox && node.kind == Kind::Paragraph)
}

fn drawing(docx: &Docx, index: u32) -> Result<u32> {
    text_box(docx, index as usize)?
        .shape
        .id
        .ok_or_else(|| refusal("editing a text box requires a unique drawing identifier"))
}

/// Read the box only after a refusal, to identify content a text edit would discard.
pub(in super::super) fn blocked_text(
    docx: &Docx,
    index: u32,
    error: &litchi_docx::document::Error,
) -> Option<String> {
    use litchi_docx::{
        BlockKind,
        document::{Error::Refused, Refusal},
    };
    let Refused {
        reason: Refusal::ComplexContent,
        ..
    } = error
    else {
        return None;
    };
    let blocks = text_box(docx, index as usize).ok()?.blocks().ok()??;
    let child = blocks.iter().find_map(|block| match block.kind() {
        BlockKind::Table => Some("table"),
        BlockKind::ContentControl => Some("content control"),
        BlockKind::Equation => Some("display equation"),
        BlockKind::Paragraph => {
            use quick_xml::events::Event;
            let mut reader = quick_xml::Reader::from_reader(block.xml_bytes());
            loop {
                match reader.read_event().ok()? {
                    Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                        b"oMath" | b"oMathPara" => break Some("math equation"),
                        b"hyperlink" => break Some("hyperlink"),
                        b"ins" => break Some("tracked insertion"),
                        b"sdt" => break Some("content control"),
                        _ => {},
                    },
                    Event::Eof => break None,
                    _ => {},
                }
            }
        },
        _ => None,
    })?;
    Some(format!(
        "/body/textbox[{}] contains a {child}, so its text cannot be edited",
        index + 1
    ))
}

fn box_error(docx: &Docx, index: u32, error: litchi_docx::document::Error) -> Error {
    match blocked_text(docx, index, &error) {
        Some(message) => Error::new(Code::UnsupportedCapability, message)
            .with_format(litchi_core::FileFormat::Docx),
        None => error.into(),
    }
}

impl Docx {
    pub(in super::super) fn add_box_paragraph(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let index = parent.address.steps()[1].ordinal;
        let id = drawing(self, index)?;
        let paragraph = new_paragraph(node.props(), self.covers_fill(node.props(), parent)?)?;
        let anchor = self.story_anchor(parent, node.placement())?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(owner) = &mut edit else {
            return Err(refusal("a text box requires the owning package"));
        };
        let mut position = None;
        owner
            .edit_text_box(id, &mut |tree| {
                position =
                    Some(tree.insert_paragraph_at(&ElementPath::body(), anchor, &paragraph)?);
                Ok(())
            })
            .map_err(|error| box_error(self, index, error))?;
        let position = position.ok_or_else(|| refusal("the text box has no story"))?;
        let position = added_position(parent, Kind::Paragraph, position)?;
        Ok((
            edit.commit(self)?,
            path_with(parent, Some((Kind::Paragraph, position))),
        ))
    }

    pub(in super::super) fn edit_box_paragraphs(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: Option<&Props<'_>>,
    ) -> Result<Commit> {
        if !nodes.iter().all(inside) {
            return Err(refusal(
                "a text box paragraph cannot be edited together with other stories",
            ));
        }
        let mut assignments = props
            .map(|p| admit_assignments(TargetKind::Paragraph, p))
            .transpose()?;
        if let Some(items) = &mut assignments {
            self.resolve_effects(nodes, items, None)?;
            self.resolve_style_names(items)?;
            if let Some(a) = items
                .iter()
                .find(|a| super::super::lists::list_setter(a.entry.access).is_some())
            {
                return Err(property_error(
                    Error::new(
                        Code::UnsupportedProperty,
                        "a text box paragraph cannot start a list",
                    ),
                    &a.key,
                ));
            }
        }
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(owner) = &mut edit else {
            return Err(refusal("a text box requires the owning package"));
        };
        for group in nodes.chunk_by(|a, b| a.address.steps()[1] == b.address.steps()[1]) {
            let index = group[0].address.steps()[1].ordinal;
            let id = drawing(self, index)?;
            let blocks = text_box(self, index as usize)?
                .blocks()?
                .ok_or_else(|| refusal("the text box has no story"))?;
            // A display equation is a paragraph of the file, but no `p` of a path.
            let positions = group
                .iter()
                .map(|node| {
                    let ordinal = Position::new(node.address.steps()[2].ordinal as usize);
                    blocks
                        .nth(litchi_docx::BlockKind::Paragraph, ordinal)
                        .and_then(|block| block.direct_position())
                        .ok_or_else(|| refusal("the text box paragraph is inside a wrapper"))
                })
                .collect::<Result<Vec<_>>>()?;
            let mut failure = None;
            let mut copies = 0;
            let result = owner.edit_text_box(id, &mut |tree| {
                copies += 1;
                for &pos in positions.iter().rev() {
                    let path = ElementPath::new([ElementStep::Paragraph(pos)]);
                    if let Some(items) = &assignments {
                        for a in items.iter() {
                            if let Err(e) = apply_story(tree, &path, TargetKind::Paragraph, a) {
                                failure = Some(paragraph_runs::refused(e, a));
                                return Err(litchi_docx::document::Error::Refused {
                                    position: pos.get(),
                                    reason: litchi_docx::document::Refusal::ComplexContent,
                                });
                            }
                        }
                    } else {
                        tree.remove_element_at(&path)?;
                    }
                }
                Ok(())
            });
            // A later copy only fails where it differs from the first.
            if let Some(error) = failure
                && copies == 1
            {
                return Err(error);
            }
            result.map_err(|error| box_error(self, index, error))?;
        }
        edit.commit(self)
    }
}
