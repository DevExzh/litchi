//! Source ranges for review and lazy decoding of the revision text.
use super::{Body, NodeId};
use crate::parser::{Parser, TrackChange, TrackedChanges};
use litchi_core::Result;
use std::ops::Range;
use std::sync::OnceLock;

#[derive(Default, Debug)]
pub(super) struct Index {
    pub(super) regions: Vec<Range<u32>>,
    pub(super) markers: Vec<(Range<u32>, NodeId, bool)>,
    changes: OnceLock<TrackedChanges>,
}

impl Index {
    pub(super) fn read(&self, xml: &str) -> Result<&TrackedChanges> {
        if let Some(held) = self.changes.get() {
            return Ok(held);
        }
        let changes = Parser::parse_tracked_changes(xml)?;
        Ok(self.changes.get_or_init(|| changes))
    }
}

impl<'a> Body<'a> {
    /// Number of declared changed regions, without decoding their contents.
    #[must_use]
    pub fn revision_count(self) -> usize {
        self.tree.revisions.as_ref().map_or(0, |r| r.regions.len())
    }

    /// Changes in declaration order with live ranges matched by ID.
    ///
    /// # Errors
    /// Returns an error for malformed declarations or unmatched ranges.
    pub fn revisions(self) -> Result<&'a [TrackChange]> {
        match &self.tree.revisions {
            None => Ok(&[]),
            Some(index) => Ok(&index.read(self.content)?.changes),
        }
    }
}
