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
        self.text_provenance.deleted_field_ends.push(self.pos);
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
            let standalone = self.current_state()?.revision_type.is_none();
            let first = self.revisions.len();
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
            // An enclosing revision can also contain ordinary text.
            if standalone {
                self.text_provenance
                    .field_revisions
                    .extend(first..self.revisions.len());
            }
        }
        Ok(())
    }
}

impl Parser<'_> {
    /// Text boxes and comments have no live field owner. Before their plain
    /// text reader sees a cache, check the leading instruction character.
    pub(in super::super) fn skip_removed_field(&mut self, inherited: bool) -> crate::Result<bool> {
        use super::{ControlWord as C, Token};
        if !matches!(self.nested_control_word(), Some(C::Field)) {
            return Ok(false);
        }
        if !inherited {
            let mut depth = 1;
            let mut instruction = false;
            let mut scope = super::super::deletions::Scope::default();
            for token in self.tokens.iter().skip(self.pos + 2) {
                scope.observe(Some(token), depth);
                match token {
                    Token::OpenBrace => depth += 1,
                    Token::CloseBrace if depth == 1 || (depth == 2 && instruction) => {
                        return Ok(false);
                    },
                    Token::CloseBrace => depth -= 1,
                    Token::Control(C::Deleted(true)) if depth == 1 => break,
                    Token::Control(C::FieldInstruction) if depth == 2 => instruction = true,
                    Token::Text(t) if instruction && !t.trim_ascii().is_empty() => break,
                    Token::Control(C::Unicode(_)) if instruction => break,
                    _ => {},
                }
            }
            if !scope.current.active {
                return Ok(false);
            }
        }
        self.text_provenance.removed_field = true;
        self.pos += 1;
        self.preserve_unknown_destination_in(crate::opaque::Context::Review)?;
        self.text_provenance.deleted_field_ends.push(self.pos - 1);
        Ok(true)
    }
}
