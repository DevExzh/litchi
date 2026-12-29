//! Project visible text without changing stored Word character positions.
use super::prelude::Document;
use crate::CpRange;
use std::borrow::Cow;

impl Document {
    /// Whether the character or paragraph properties contain tracked changes.
    #[must_use]
    pub fn has_tracked_changes(&self) -> bool {
        self.0.has_revisions
    }

    /// Tracked deletions in all stories, ordered by stored UTF-16 position.
    /// Includes the source of a move. Adjacent runs may have different formatting.
    #[must_use]
    pub fn deleted_ranges(&self) -> &[CpRange] {
        &self.0.deletions
    }

    /// Stored text in a range, omitting tracked deletions. Use
    /// [`Self::text_in_range`] for the original characters, including deletions.
    #[must_use]
    pub fn current_text_in_range(&self, range: CpRange) -> Cow<'_, str> {
        let ranges = self.deleted_ranges();
        let first = ranges.partition_point(|r| r.end <= range.start);
        let mut rest = &ranges[first..];
        if rest.first().is_none_or(|r| r.start >= range.end) {
            return Cow::Borrowed(self.text_in_range(range));
        }
        let mut result = String::new();
        let mut start = range.start;
        while let [removed, tail @ ..] = rest {
            if removed.start >= range.end {
                break;
            }
            result.push_str(self.0.text_extractor.text_at_range(start, removed.start));
            start = removed.end;
            rest = tail;
        }
        result.push_str(self.0.text_extractor.text_at_range(start, range.end));
        Cow::Owned(result)
    }
}
