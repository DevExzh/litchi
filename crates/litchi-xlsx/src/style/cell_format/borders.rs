//! Border information needed in addition to the visible lines.

use super::{Border, Format, Side, component};
use crate::style::BorderEdge;

#[derive(Debug, Default, PartialEq)]
pub(crate) struct BorderRecord {
    pub(crate) border: Border,
    pub(super) seen: u16,
    pub(super) hidden_colors: u16,
}

impl BorderRecord {
    pub(crate) fn present(&self, edge: BorderEdge) -> bool {
        self.seen & edge.bit() != 0
    }

    pub(crate) fn has_hidden_color(&self, edge: BorderEdge) -> bool {
        self.hidden_colors & edge.bit() != 0
    }
}

impl Format {
    pub(crate) fn border_record(&self) -> Option<&BorderRecord> {
        component(&self.table.borders, self.record().border)
    }

    /// Excel uses a logical edge in preference to a physical one, even
    /// when the logical element explicitly has no line.
    #[doc(hidden)]
    #[must_use]
    pub fn side_borders(&self) -> (Option<&Side>, Option<&Side>) {
        let Some(record) = self.border_record() else {
            return (None, None);
        };
        let border = &record.border;
        let left = if record.present(BorderEdge::Start) {
            &border.start
        } else {
            &border.left
        };
        let right = if record.present(BorderEdge::End) {
            &border.end
        } else {
            &border.right
        };
        (left.as_ref(), right.as_ref())
    }
}
