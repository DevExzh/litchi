//! The paragraph paths of a text box are local to its Word story.
use super::super::{shape::text_box, structure::new_paragraph};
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

impl Docx {
    pub(in super::super) fn add_box_paragraph(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let id = drawing(self, parent.address.steps()[1].ordinal)?;
        let paragraph = new_paragraph(node.props())?;
        let anchor = self.story_anchor(parent, node.placement())?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(owner) = &mut edit else {
            return Err(refusal("a text box requires the owning package"));
        };
        let mut position = None;
        owner.edit_text_box(id, &mut |tree| {
            position = Some(tree.insert_paragraph_at(&ElementPath::body(), anchor, &paragraph)?);
            Ok(())
        })?;
        let position = position.ok_or_else(|| refusal("the text box has no story"))?;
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
            let id = drawing(self, group[0].address.steps()[1].ordinal)?;
            let mut failure = None;
            let mut copies = 0;
            let result = owner.edit_text_box(id, &mut |tree| {
                copies += 1;
                for node in group.iter().rev() {
                    let pos = Position::new(node.address.steps()[2].ordinal as usize);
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
            result?;
        }
        edit.commit(self)
    }
}
