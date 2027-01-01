//! Attach exact byte ranges to the active run while the parser still
//! knows which tokens are text and which belong to another destination.
mod embedded;
mod paragraph;

use super::{ControlWord as C, Parser, Token, ceiling, control_symbol_text};
use crate::review::{
    RevisionKind as Kind, TrackedChange,
    changes::{Detail, Part, Role},
};
use std::ops::Range;

impl Parser<'_> {
    fn owner(&self) -> Option<usize> {
        self.states.last()?.change.map(|i| i.get() as usize - 1)
    }

    fn change(&mut self) -> Option<&mut TrackedChange> {
        let i = self.owner()?;
        self.text_provenance.tracking.as_mut()?.changes.get_mut(i)
    }

    pub(super) fn change_part(&mut self, owner: Option<usize>, tokens: Range<usize>, role: Role) {
        let (Some(owner), Some(bytes), Some(tracking)) = (
            owner,
            self.token_bytes(&tokens),
            &mut self.text_provenance.tracking,
        ) else {
            return;
        };
        if tracking.error.is_some() {
            return;
        }
        // The revision count is limited to 65,536.
        let owner = owner as u32;
        if let Some(last) = tracking.parts.last_mut()
            && role != Role::Previous
            && last.owner == owner
            && last.role == role
            && last.bytes.end == bytes.start
        {
            last.bytes.end = bytes.end;
        } else {
            tracking.parts.push(Part { owner, bytes, role });
        }
    }

    fn new_change(&mut self, kind: Kind, overlap: bool) -> Option<usize> {
        let tracking = self
            .text_provenance
            .tracking
            .get_or_insert_with(Default::default);
        if tracking.error.is_some() {
            return None;
        }
        if let Err(error) = ceiling::REVISION_COUNT.check(tracking.changes.len() + 1) {
            tracking.error = Some(error);
            return None;
        }
        tracking.changes.push(TrackedChange {
            kind,
            author: None,
            date: None,
            text: smallvec::SmallVec::new(),
            detail: None,
            overlap,
            different_copy: false,
            hidden_note: false,
            embedded: false,
        });
        Some(tracking.changes.len() - 1)
    }

    // A revision author on its own does not make a formatting revision.
    // Word also requires the saved properties before the first character.
    fn has_previous_format(&self) -> bool {
        for (i, t) in self.tokens.iter().enumerate().skip(self.pos) {
            match t {
                Token::OpenBrace => {
                    return matches!(
                        self.tokens.get(i + 1..i + 3),
                        Some([
                            Token::Control(C::IgnorableDestination),
                            Token::Control(C::Unknown("oldcprops", _))
                        ])
                    );
                },
                Token::Control(C::Unknown("crauth", _)) => return false,
                Token::Control(_) => {},
                Token::Text(t) if t.is_empty() => {},
                _ => return false,
            }
        }
        false
    }

    pub(super) fn change_control(&mut self, control: &C<'_>) {
        // The lexer reads the source of a move and a zero parameter as
        // deletions. Neither starts another change inside a deletion.
        let word = match control {
            C::Deleted(_) => self
                .token_bytes(&(self.pos.saturating_sub(1)..self.pos))
                .and_then(|range| self.source?.as_bytes().get(range))
                .unwrap_or_default()
                .trim_ascii_end(),
            _ => &[],
        };
        let moved = word.starts_with(br"\mvf");
        let repeats = (moved || word.ends_with(b"0"))
            && self
                .change()
                .is_some_and(|old| matches!(old.kind, Kind::Deletion | Kind::MovedFrom));
        let kind = match control {
            C::Deleted(_) if repeats => None,
            C::Revised(true) => Some(Kind::Insertion),
            C::Deleted(true) => Some(Kind::Deletion),
            C::Unknown("crauth", _) => {
                if self.has_previous_format() {
                    Some(Kind::FormatChange)
                } else {
                    return;
                }
            },
            _ => None,
        };
        if let Some(kind) = kind
            && !self.continues_change(kind)
        {
            let overlap = self.change().is_some_and(|old| {
                // A second author can take over the same run property.
                // Simultaneous insertion and deletion are independent flags.
                if old.kind == kind && matches!(kind, Kind::Insertion | Kind::Deletion) {
                    return false;
                }
                old.overlap = true;
                true
            });
            let Some(index) = self.new_change(kind, overlap) else {
                return;
            };
            if let Some(state) = self.states.last_mut() {
                state.change = std::num::NonZeroU32::new((index + 1) as u32);
            }
        }
        let Some(change) = self.change() else { return };
        match control {
            C::RevisionAuthor(n) | C::DeletedRevisionAuthor(n) | C::Unknown("crauth", Some(n)) => {
                change.author = Some(*n)
            },
            C::RevisionDate(n) | C::DeletedRevisionDate(n) | C::Unknown("crdate", Some(n)) => {
                change.date = Some(*n)
            },
            C::Deleted(_) if moved => change.kind = Kind::MovedFrom,
            // Word restores the insertion of an object if its run still
            // carries this flag after the other revision marks are gone.
            C::Unknown("threaded", None) if change.kind == Kind::Insertion => {},
            C::Unknown("mvt", _) => change.kind = Kind::MovedTo,
            C::Unknown("mvauth", n) => change.author = *n,
            C::Unknown("mvdate", n) => change.date = *n,
            // Word keeps the run tracked through a zero toggle, including
            // text in nested groups. The closing brace restores the owner.
            C::Revised(_) | C::Deleted(_) => {},
            _ => return,
        }
        self.change_part(
            self.owner(),
            self.pos.saturating_sub(1)..self.pos,
            Role::Mark,
        );
    }

    // Word combines repeated revision switches in one scope when the
    // author and time still match, even across a zero toggle.
    fn continues_change(&mut self, kind: Kind) -> bool {
        let Some(old) = self.change() else {
            return false;
        };
        if old.kind != kind || !matches!(kind, Kind::Insertion | Kind::Deletion) {
            return false;
        }
        let identity = (old.author, old.date);
        let (mut author, mut date) = (None, None);
        for token in self.tokens.iter().skip(self.pos) {
            match token {
                Token::Control(C::RevisionAuthor(n) | C::DeletedRevisionAuthor(n)) => {
                    author = Some(*n)
                },
                Token::Control(C::RevisionDate(n) | C::DeletedRevisionDate(n)) => date = Some(*n),
                Token::Control(c) if c.is_character_formatting() => {},
                Token::Text(t) if t.is_empty() => {},
                _ => break,
            }
        }
        (author, date) == identity
    }

    // Restoring a deleted reference can expose previously hidden changes
    // in its note. Keep the reference owner for the readback check.
    pub(super) fn hidden_note_changes(&mut self, start: usize) {
        if self.tokens.get(start..self.pos).is_some_and(|tokens| {
            tokens.iter().any(|t| {
                matches!(
                    t,
                    Token::Control(
                        C::Deleted(true)
                            | C::Revised(true)
                            | C::Unknown("oldpprops" | "oldcprops", _)
                    )
                )
            })
        }) && let Some(change) = self.change()
        {
            change.hidden_note = true;
        }
    }

    pub(super) fn tracked_destination(&mut self, start: usize) {
        let Some(Token::Control(c)) = self.tokens.get(start + 2) else {
            return;
        };
        match c {
            C::MoveFromStart | C::MoveToStart | C::MoveFromEnd | C::MoveToEnd => {
                self.story_move(start, matches!(c, C::MoveFromStart | C::MoveToStart));
                return;
            },
            C::Unknown("oldpprops", _) => return self.paragraph_change(start),
            C::Unknown("oldcprops", _)
                if self.change().is_some_and(|c| c.kind == Kind::FormatChange) => {},
            _ => return,
        }
        self.change_part(self.owner(), start..self.pos, Role::Previous);
        let mut old = Vec::new();
        for i in start + 3..self.pos.saturating_sub(1) {
            match self.tokens.get(i) {
                Some(Token::Control(
                    C::Unknown("crauth" | "crdate", _) | C::InsertRsid(_) | C::CharStyleRsid(_),
                )) => continue,
                Some(Token::Text(t)) if t.is_empty() => continue,
                Some(Token::Control(c)) if c.is_character_formatting() => {
                    let Some(raw) = self
                        .token_bytes(&(i..i + 1))
                        .and_then(|r| self.source?.as_bytes().get(r))
                    else {
                        return;
                    };
                    old.extend_from_slice(raw);
                },
                _ => return,
            }
        }
        if !old.is_empty()
            && let Some(change) = self.change()
        {
            change.detail = Some(Box::new(Detail::Previous(old)));
        }
    }

    // Headers, notes and cells keep their move bookmarks as opaque
    // destinations. Bind the closing marker only when the tag matches.
    fn story_move(&mut self, start: usize, opening: bool) {
        let Some(Token::Text(value)) = self.tokens.get(start + 3) else {
            return;
        };
        let Some(tag) = value.split_ascii_whitespace().next() else {
            return;
        };
        if tag.len() > crate::move_bookmark::MAX_MOVE_BOOKMARK_TAG_BYTES
            || !tag.bytes().all(|b| b.is_ascii_alphanumeric())
        {
            return;
        }
        if opening {
            let owner = self.move_start(start, tag);
            if let Some(tracking) = &mut self.text_provenance.tracking {
                if let Some(i) = tracking.open_move
                    && let Some(open) = tracking.changes.get_mut(i)
                {
                    open.overlap = true;
                }
                tracking.open_move = owner;
            }
        } else if let Some(t) = &mut self.text_provenance.tracking
            && let Some(i) = t.open_move
            && t.changes.get(i).is_some_and(|c| c.move_tag() == Some(tag))
        {
            t.open_move = None;
            self.change_part(Some(i), start..self.pos, Role::Mark);
        }
    }

    pub(super) fn move_start(&mut self, start: usize, tag: &str) -> Option<usize> {
        let owner = self.owner();
        self.change()?.detail = Some(Box::new(Detail::Move(tag.into())));
        self.change_part(owner, start..self.pos, Role::Mark);
        owner
    }

    #[inline(never)]
    pub(super) fn change_text(&mut self, text: &str) {
        let (Some(i), Some(tracking)) = (self.owner(), &mut self.text_provenance.tracking) else {
            return;
        };
        if tracking.error.is_some() {
            return;
        }
        let Some(change) = tracking.changes.get_mut(i) else {
            return;
        };
        tracking.text_bytes = tracking.text_bytes.saturating_add(text.len());
        tracking.error = ceiling::AGGREGATE_REVISION_TEXT_BYTES
            .check(tracking.text_bytes)
            .and_then(|()| {
                ceiling::REVISION_TEXT_BYTES.check(change.text.len().saturating_add(text.len()))
            })
            .err();
        if tracking.error.is_none() {
            change.text.extend_from_slice(text.as_bytes());
        }
    }

    pub(super) fn body_change(&mut self, start: usize) {
        let Some(owner) = self.owner() else { return };
        match self.tokens.get(start) {
            // Word tracks a whole row by its terminator.
            Some(Token::Control(C::TableRow)) => {
                if let Some(table) = &self.current_table
                    && let Some(row) = table.row_count().checked_sub(1)
                    && let Some(tracking) = &mut self.text_provenance.tracking
                    && tracking.error.is_none()
                {
                    tracking
                        .rows
                        .push(((start, owner), (self.tables.len(), row)));
                }
                return;
            },
            Some(Token::Text(t)) if !t.is_empty() => {},
            Some(Token::Control(
                C::Unicode(_) | C::Par | C::Line | C::Page(_) | C::Column(_) | C::Tab,
            )) => {},
            Some(Token::Control(c)) if control_symbol_text(c).is_some() => {},
            _ => return,
        }
        self.change_part(Some(owner), start..self.pos, Role::Text);
    }

    pub(super) fn story_symbol(&mut self) {
        let Some(Token::Control(c)) = self.tokens.get(self.pos) else {
            return;
        };
        let text = match c {
            C::Par | C::Line => "\n",
            C::Tab => "\t",
            _ => {
                let Some(text) = control_symbol_text(c) else {
                    return;
                };
                text
            },
        };
        self.story_text(self.pos, self.pos + 1, text);
    }

    pub(super) fn story_text(&mut self, start: usize, end: usize, text: &str) {
        self.change_text(text);
        self.change_part(self.owner(), start..end, Role::Text);
    }
}
