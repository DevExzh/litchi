//! Text projection omits the anchors inside a drawing or VML text box.

use super::{Aspect, Cause, Node, NoteKind, Place, Reader, Result, StoryKind};

impl Reader<'_, '_> {
    pub(super) fn box_references(&mut self, node: Node<'_>, location: Place) -> Result<()> {
        for child in node.elements() {
            match child.name() {
                "footnoteReference" | "endnoteReference" => {
                    let (place, cause) = match self.note_reference(child) {
                        Some((kind, index)) => {
                            let story = match kind {
                                NoteKind::Footnote => StoryKind::Footnote,
                                NoteKind::Endnote => StoryKind::Endnote,
                            };
                            (Place::Note { story, index }, Cause::NotRepresentable)
                        },
                        None => (location, Cause::Unreadable),
                    };
                    self.recorder
                        .dropped(Aspect::FootnotesEndnotes, place, cause)?;
                },
                "AlternateContent" => {
                    if let Some(choice) = child.child("Choice").or_else(|| child.child("Fallback"))
                    {
                        self.box_references(choice, location)?;
                    }
                },
                _ => self.box_references(child, location)?,
            }
        }
        Ok(())
    }
}
