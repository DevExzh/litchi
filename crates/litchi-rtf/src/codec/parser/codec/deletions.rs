//! Deletions captured in the local coordinates of a secondary story.
//! A nested field has no field index until it closes, so its parent keeps
//! its own pending runs until the parser knows the final owner.

use super::{ControlWord as C, Parser, State, Token, control_symbol_text};
use crate::model::provenance::LinkFormat;
use crate::review::{DeletedRun, DeletionStory};

#[derive(Clone, Copy, Default)]
pub(super) struct Deletion {
    pub(super) active: bool,
    inserted: bool,
    pub(super) format: LinkFormat,
    pub(super) author: Option<i32>,
    pub(super) date: Option<i32>,
}

impl Deletion {
    pub(super) fn inherited(state: &State) -> Self {
        Self {
            active: state.revision_type == Some(crate::RevisionType::Deletion),
            inserted: state.revision_overlap
                || state.revision_type == Some(crate::RevisionType::Insertion),
            format: LinkFormat::inherited(state.formatting),
            author: state.revision_author_id,
            date: state.revision_date,
        }
    }

    pub(super) fn control(&mut self, control: &C<'_>) {
        match *control {
            C::Revised(on) => self.inserted = on || self.active,
            C::Deleted(active) if active != self.active => {
                *self = Self {
                    active,
                    inserted: self.inserted,
                    format: self.format,
                    ..Self::default()
                }
            },
            C::Bold(value) => self.format.bold = Some(value),
            C::Italic(value) => self.format.italic = Some(value),
            C::Plain => self.format = LinkFormat::default(),
            C::DeletedRevisionAuthor(value) | C::RevisionAuthor(value) => {
                self.author = (value >= 0).then_some(value);
            },
            C::DeletedRevisionDate(value)
            | C::RevisionDate(value)
            | C::Unknown("deldttm", Some(value)) => self.date = Some(value),
            _ => {},
        }
    }

    pub(super) fn record(
        self,
        runs: &mut Vec<DeletedRun>,
        position: usize,
        preceding_events: usize,
        source: &crate::model::provenance::TextProvenance,
        text: &str,
    ) {
        // Rejecting a deletion of an insertion also rejects the insertion.
        if self.inserted {
            return;
        }
        let preceding_equations = source.equations.len();
        let preceding_pictures = source.placements.as_ref().map_or(0, |p| p.stories.len());
        if let Some(last) = runs.last_mut()
            && last.position == position
            && last.preceding_events == preceding_events
            && last.preceding_equations == preceding_equations
            && last.preceding_pictures == preceding_pictures
            && last.format == self.format
            && last.author == self.author
            && last.date == self.date
        {
            last.text.push_str(text);
        } else {
            runs.push(DeletedRun {
                position,
                preceding_events,
                preceding_equations,
                preceding_pictures,
                format: self.format,
                author: self.author,
                date: self.date,
                text: text.to_owned(),
            });
        }
    }
}

impl Parser<'_> {
    /// A deleted paragraph mark in a cell joins two paragraphs of that cell.
    /// It covers no run of the body, so body edits need not wait for a review.
    pub(super) fn detach_cell_marks(&mut self) {
        if !self.revisions.iter().any(crate::Revision::is_deleted_mark) {
            return;
        }
        let mut events = Vec::new();
        for table in &self.tables {
            table.collect_revision_events(&mut events);
        }
        let marks = events.iter().filter_map(|event| match event {
            crate::CellStoryEvent::RevisionDeletion(at) => self
                .revisions
                .get(at.index)
                .is_some_and(crate::Revision::is_deleted_mark)
                .then_some(at.index),
            _ => None,
        });
        let detached = &mut self.text_provenance.detached_revisions;
        detached.extend(marks);
        detached.sort_unstable();
        detached.dedup();
    }

    pub(super) fn store_deletions(&mut self, story: DeletionStory, runs: Vec<DeletedRun>) {
        if !runs.is_empty() {
            self.text_provenance.deletions.insert(story, runs);
        }
    }

    // Consume Unicode and its fallback together. In particular a fallback
    // byte can share a lexer token with the rest of the deleted word.
    pub(super) fn deleted_story_text(
        &mut self,
        runs: &mut Vec<DeletedRun>,
        pending_break: bool,
    ) -> crate::Result<bool> {
        let Some(state) = self
            .states
            .last()
            .filter(|s| s.revision_type == Some(crate::RevisionType::Deletion))
        else {
            return Ok(false);
        };
        let deletion = Deletion::inherited(state);
        let (position, events) = match state.destination {
            super::Destination::Header | super::Destination::Footer => (
                self.current_hf_story_offset + usize::from(pending_break),
                self.current_hf_story_events.len(),
            ),
            _ => (
                self.current_note_buffer.len(),
                self.current_note_story_events.len(),
            ),
        };
        let decoded;
        let text = match self.tokens.get(self.pos) {
            Some(Token::Text(_) | Token::Control(C::Unicode(_))) => {
                decoded = self.parse_story_text_run()?;
                decoded.as_str()
            },
            Some(Token::Control(c)) => {
                let value = match c {
                    C::Tab => "\t",
                    C::Par | C::Line => "\n",
                    _ => match control_symbol_text(c) {
                        Some(s) => s,
                        None => return Ok(false),
                    },
                };
                if self.text_provenance.tracking.is_some() {
                    self.story_text(self.pos, self.pos + 1, value);
                }
                self.pos += 1;
                value
            },
            _ => return Ok(false),
        };
        deletion.record(runs, position, events, &self.text_provenance, text);
        Ok(true)
    }
}

/// For readers that consume nested groups without pushing a parser State.
/// Save the inherited flag only at depths where a control changes it.
#[derive(Default)]
pub(super) struct Scope {
    pub(super) current: Deletion,
    stack: Vec<(usize, Deletion)>,
}

impl Scope {
    pub(super) fn new(current: Deletion) -> Self {
        Self {
            current,
            stack: Vec::new(),
        }
    }

    pub(super) fn observe(&mut self, token: Option<&Token<'_>>, depth: usize) {
        match token {
            Some(Token::CloseBrace) => {
                if self.stack.last().is_some_and(|&(level, _)| level == depth)
                    && let Some((_, saved)) = self.stack.pop()
                {
                    self.current = saved;
                }
            },
            Some(Token::Control(c))
                if self.current.active || matches!(c, C::Deleted(true) | C::Revised(_)) =>
            {
                if self.stack.last().is_none_or(|&(level, _)| level != depth) {
                    self.stack.push((depth, self.current));
                }
                self.current.control(c);
            },
            _ => {},
        }
    }
}

impl State {
    /// Return whether the original markup needs reporting. Word removes a
    /// run marked both inserted and deleted on either review decision.
    pub(super) fn review_control(&mut self, word: &C<'_>) -> bool {
        use crate::RevisionType::{Deletion, Insertion};
        match *word {
            C::Revised(true) | C::Deleted(true) => {
                let kind = if matches!(word, C::Deleted(_)) {
                    Deletion
                } else {
                    Insertion
                };
                if let Some(old) = self.revision_type {
                    if old != kind {
                        self.revision_overlap = true;
                        self.revision_type = Some(Deletion);
                    }
                    return true;
                }
                self.revision_type = Some(kind);
            },
            // Inside a deletion Word treats even a zero parameter as
            // another revision mark until the enclosing group ends.
            C::Revised(false) if self.revision_type == Some(Deletion) => {
                self.revision_overlap = true;
                return true;
            },
            C::Revised(false) | C::Deleted(false) => {
                if self.revision_type == Some(Insertion) {
                    self.revision_type = None;
                    self.revision_author_id = None;
                    self.revision_date = None;
                    self.revision_event_id = None;
                }
            },
            C::RevisionAuthor(id) | C::DeletedRevisionAuthor(id)
                if id >= 0
                    && self.revision_author_id.is_none()
                    && self.revision_type.is_some()
                    && (!matches!(word, C::DeletedRevisionAuthor(_))
                        || self.revision_type == Some(Deletion)) =>
            {
                self.revision_author_id = Some(id);
            },
            C::RevisionDate(date) | C::DeletedRevisionDate(date)
                if self.revision_date.is_none()
                    && self.revision_type.is_some()
                    && (!matches!(word, C::DeletedRevisionDate(_))
                        || self.revision_type == Some(Deletion)) =>
            {
                self.revision_date = Some(date);
            },
            _ => return true,
        }
        false
    }
}
