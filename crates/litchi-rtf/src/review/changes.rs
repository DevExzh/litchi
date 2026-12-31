//! Run revisions in the order their controls occur across all stories.
use super::RevisionKind;
use std::ops::Range;

/// A tracked text run, including changes in headers, footers and notes.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TrackedChange {
    /// The operation recorded by the author.
    pub kind: RevisionKind,
    /// Zero-based index in the revision-author table, if supplied.
    pub author: Option<i32>,
    /// Packed RTF date and time.
    pub date: Option<i32>,
    /// Decoded text, including deleted characters.
    pub text: String,
    pub(crate) tag: Option<Box<str>>,
    pub(crate) previous: Option<Vec<u8>>,
    pub(crate) overlap: bool,
}

impl crate::Package {
    /// Tracked text and character-format changes in source order.
    #[must_use]
    pub fn tracked_changes(&self) -> &[TrackedChange] {
        self.model()
            .text_provenance()
            .tracking
            .as_deref()
            .map_or(&[], |t| &t.changes)
    }
}

#[derive(Clone, Debug, Default)]
pub(crate) struct Tracking {
    pub changes: Vec<TrackedChange>,
    pub parts: Vec<Part>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Role {
    Mark,
    Text,
    Previous,
}

#[derive(Clone, Debug)]
pub(crate) struct Part {
    pub owner: usize,
    pub bytes: Range<usize>,
    pub role: Role,
}
