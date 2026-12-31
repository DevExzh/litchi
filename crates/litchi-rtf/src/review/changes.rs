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
    pub open_move: Option<usize>,
    pub text_bytes: usize,
    pub error: Option<crate::Error>,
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
