//! Paragraph outline levels and table row borders on the primary DOC edit.
//!
//! Assignments are staged together against one immutable source. The
//! resulting primary edit can stage further changes and publishes an exact,
//! reversible package patch. Direct property-table changes are retained as
//! auxiliary changes and are refused by semantic-only patch replay.

mod transfer;

use litchi_core::Position;

use crate::{Edit, EditOptions, Package};

/// A formatting assignment resolved against the source body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Assignment {
    /// Apply a native paragraph style before other direct formatting.
    ParagraphStyle(Position, u16),
    /// Set an ordinary body paragraph's zero-based outline level. Nine
    /// means body text. Built-in Heading styles determine their own level.
    OutlineLevel(Position, u8),
    /// Set the supplied default border sides on each row of a top-level
    /// body table. Unspecified sides and direct cell borders are preserved.
    TableBorders(Position, crate::writer::tap::TableBorders),
}

/// Source-specific PAPX replacement prepared before rebuilding the row FKPs.
pub(crate) struct RowEdit {
    pub(crate) mark: u32,
    pub(crate) papx: Vec<u8>,
    /// Offset of the Data pointer inside `papx` and the new PrcData body.
    pub(crate) indirect: Option<(usize, Vec<u8>)>,
}

impl Package {
    /// Start a primary edit with the specified direct formatting already
    /// staged. Limits and edit protection are intersected with the retained
    /// source policy. An error discards all assignments in this call.
    pub fn edit_with_formatting(
        &self,
        options: EditOptions,
        assignments: &[Assignment],
    ) -> crate::package::edit::Result<Edit<'static>> {
        // Use the ordinary opener for version/encryption admission, including
        // an empty assignment list, which stays lazy.
        let edit = self.edit_with_options(options.clone())?;
        if assignments.is_empty() {
            return Ok(edit);
        }
        let options = self.constrained_edit_options(options);
        let mut body = self.body_snapshot(&options)?.edit()?;
        for &assignment in assignments {
            body.set_formatting(self, assignment)?;
        }
        Ok(Edit::from_body(
            self.clone().with_edit_options(&options),
            body,
        ))
    }
}
