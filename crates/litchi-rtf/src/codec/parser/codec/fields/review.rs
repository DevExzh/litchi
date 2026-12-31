//! The first instruction character determines whether the field itself is deleted.
//! A deletion later in the instruction removes only that part of the operand.

use super::super::{Destination, Parser, deletions::Deletion};
use crate::review::DeletedRun;

impl Parser<'_> {
    pub(in super::super) fn story_field(
        &mut self,
        parent: &mut Vec<DeletedRun>,
    ) -> crate::Result<()> {
        self.parse_field_with_deletion(Deletion::inherited(self.current_state()?), Some(parent))
    }

    pub(super) fn removed_field(
        &mut self,
        removed: Deletion,
        runs: Vec<DeletedRun>,
        position: usize,
        parent: Option<&mut Vec<DeletedRun>>,
    ) -> crate::Result<()> {
        self.text_provenance.removed_field = true;
        if let Some(parent) = parent {
            let preceding = match self.current_state()?.destination {
                Destination::Header | Destination::Footer => self.current_hf_story_events.len(),
                Destination::FieldResult => {
                    self.current_field_drawing_capture_mut()?.story_events.len()
                },
                _ => self.current_note_story_events.len(),
            };
            for mut run in runs {
                run.position = position;
                run.preceding_events = preceding;
                parent.push(run);
            }
        } else {
            // Body fields have their own parser group. Its inherited state
            // expires on close and cannot leak into the following run.
            for run in runs {
                let state = self.current_state_mut()?;
                let author = run.author.or(removed.author);
                let date = run.date.or(removed.date);
                if state.revision_type != Some(crate::RevisionType::Deletion)
                    || state.revision_author_id != author
                    || state.revision_date != date
                {
                    state.revision_type = Some(crate::RevisionType::Deletion);
                    state.revision_event_id = None;
                    state.revision_author_id = author;
                    state.revision_date = date;
                }
                self.append_semantic_text(&run.text)?;
            }
        }
        Ok(())
    }
}
