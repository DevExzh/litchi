//! Attach exact byte ranges to the active run while the parser still
//! knows which tokens are text and which belong to another destination.
use super::{ControlWord as C, Parser, Token, control_symbol_text};
use crate::review::{
    RevisionKind as Kind, TrackedChange,
    changes::{Part, Role},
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
        let kind = match control {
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
        if let Some(kind) = kind {
            let overlap = self.owner().is_some();
            if let Some(old) = self.change() {
                old.overlap = true;
            }
            let tracking = self
                .text_provenance
                .tracking
                .get_or_insert_with(Default::default);
            tracking.changes.push(TrackedChange {
                kind,
                author: None,
                date: None,
                text: String::new(),
                tag: None,
                previous: None,
                overlap,
            });
            if let Some(state) = self.states.last_mut() {
                state.change = std::num::NonZeroU32::new(tracking.changes.len() as u32);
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
            C::Unknown("mvf", _) => change.kind = Kind::MovedFrom,
            C::Unknown("mvt", _) => change.kind = Kind::MovedTo,
            C::Unknown("mvauth", n) => change.author = *n,
            C::Unknown("mvdate", n) => change.date = *n,
            C::Revised(false) | C::Deleted(false) => change.overlap = true,
            C::Revised(true) | C::Deleted(true) => {},
            _ => return,
        }
        self.change_part(
            self.owner(),
            self.pos.saturating_sub(1)..self.pos,
            Role::Mark,
        );
        if matches!(control, C::Revised(false) | C::Deleted(false))
            && let Some(s) = self.states.last_mut()
            && s.revision_type.is_none()
        {
            s.change = None;
        }
    }

    pub(super) fn previous_format(&mut self, start: usize) {
        if !matches!(
            self.tokens.get(start + 2),
            Some(Token::Control(C::Unknown("oldcprops", _)))
        ) || self.owner().is_none()
        {
            return;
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
        if let Some(change) = self.change() {
            change.previous = Some(old);
        }
    }

    pub(super) fn move_start(&mut self, start: usize, tag: &str) -> Option<usize> {
        let owner = self.owner();
        self.change()?.tag = Some(tag.into());
        self.change_part(owner, start..self.pos, Role::Mark);
        owner
    }

    pub(super) fn change_text(&mut self, text: &str) {
        if let Some(change) = self.change() {
            change.text.push_str(text);
        }
    }

    pub(super) fn body_change(&mut self, start: usize) {
        let Some(owner) = self.owner() else { return };
        match self.tokens.get(start) {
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
