//! Source ranges for review and lazy decoding of the revision text.
use super::{Body, NodeId};
use crate::parser::{TrackChange, TrackedChanges, codec};
use litchi_core::Result;
use std::ops::Range;
use std::sync::OnceLock;

#[derive(Default, Debug)]
pub(super) struct Index {
    pub(super) regions: Vec<Range<u32>>,
    pub(super) markers: Vec<(Range<u32>, NodeId, bool)>,
    changes: OnceLock<(TrackedChanges, Option<String>)>,
}

impl Index {
    pub(super) fn read(&self, xml: &str) -> Result<&TrackedChanges> {
        if let Some(held) = self.changes.get() {
            return Ok(&held.0);
        }
        let mut changes = codec::parse_change_declarations(xml, true)?;
        let problem = codec::correlate_change_ranges(xml, &mut changes.changes)?;
        Ok(&self.changes.get_or_init(|| (changes, problem)).0)
    }
}

impl<'a> Body<'a> {
    /// Number of declared changed regions, without decoding their contents.
    #[must_use]
    pub fn revision_count(self) -> usize {
        self.tree.revisions.as_ref().map_or(0, |r| r.regions.len())
    }

    /// An incomplete range omitted from the most recent revision listing.
    #[doc(hidden)]
    pub fn revision_warning(self) -> Option<&'a str> {
        self.tree.revisions.as_ref()?.changes.get()?.1.as_deref()
    }

    /// Changes in declaration order with live ranges matched by ID.
    ///
    /// # Errors
    /// Returns an error for malformed declarations or invalid range references.
    pub fn revisions(self) -> Result<&'a [TrackChange]> {
        match &self.tree.revisions {
            None => Ok(&[]),
            Some(index) => Ok(&index.read(self.content)?.changes),
        }
    }
}
