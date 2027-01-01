//! Run revisions in the order their controls occur across all stories.
use super::RevisionKind;
use std::ops::Range;

/// A tracked change to text, a row end or formatting in an RTF story.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TrackedChange {
    /// The operation recorded by the author.
    pub kind: RevisionKind,
    /// Zero-based index in the revision-author table, if supplied.
    pub author: Option<i32>,
    /// Packed RTF date and time.
    pub date: Option<i32>,
    // Keep short edits inline. Only moves and formatting changes have
    // a second payload.
    pub(crate) text: smallvec::SmallVec<[u8; 16]>,
    pub(crate) detail: Option<Box<Detail>>,
    pub(crate) overlap: bool,
    pub(crate) different_copy: bool,
    pub(crate) hidden_note: bool,
    /// Inside a field, drawing or equation, or a saved paragraph format.
    pub(crate) embedded: bool,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) enum Detail {
    Move(String),
    Previous(Vec<u8>),
}

impl TrackedChange {
    /// Decoded text, including deleted characters.
    #[must_use]
    pub fn text(&self) -> &str {
        // Every append copies a complete str from the story decoder.
        std::str::from_utf8(&self.text).unwrap_or_default()
    }

    /// The tag shared by both ends of a named move.
    #[must_use]
    pub fn move_tag(&self) -> Option<&str> {
        match self.detail.as_deref() {
            Some(Detail::Move(tag)) => Some(tag),
            _ => None,
        }
    }
}

impl TrackedChange {
    /// Whether a review of all changes must leave this one in the document:
    /// a change in a field, drawing or equation that overlaps another one,
    /// or a rejected paragraph format whose saved properties are incomplete.
    /// Reviewing it alone is refused.
    #[must_use]
    pub fn needs_word(&self, action: crate::edit::ReviewAction) -> bool {
        self.embedded
            && (self.overlap
                || self.different_copy
                || action == crate::edit::ReviewAction::Reject
                    && self.kind == RevisionKind::FormatChange
                    && !matches!(self.detail.as_deref(), Some(Detail::Previous(_))))
    }
}

impl crate::Package {
    /// Tracked text, row ends and formatting changes in source order.
    ///
    /// # Errors
    /// Returns the revision limit error if the combined stories exceed
    /// the revision count or text budget. Other reads remain available.
    pub fn tracked_changes(&self) -> crate::Result<&[TrackedChange]> {
        let Some(tracking) = &self.model().text_provenance().tracking else {
            return Ok(&[]);
        };
        if let Some(error) = &tracking.error {
            return Err(error.clone());
        }
        Ok(&tracking.changes)
    }
}

#[derive(Clone, Debug, Default)]
pub(crate) struct Tracking {
    pub changes: Vec<TrackedChange>,
    pub parts: Vec<Part>,
    /// Saved paragraph definitions that Word treats as unchanged.
    pub unchanged: Vec<Range<usize>>,
    /// End of the outer field, equation or drawing already visited.
    pub embedded_end: usize,
    pub open_move: Option<usize>,
    /// Body rows keyed by the terminating token and its revision owner.
    pub rows: Vec<((usize, usize), (usize, usize))>,
    /// Opening token of the last tracked object, which may be the only change in a group.
    pub last_object: usize,
    pub text_bytes: usize,
    pub error: Option<crate::Error>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Role {
    Mark,
    Text,
    Previous,
    Container,
    Drawing,
}

#[derive(Clone, Debug)]
pub(crate) struct Part {
    pub owner: u32,
    pub bytes: Range<usize>,
    pub role: Role,
}
