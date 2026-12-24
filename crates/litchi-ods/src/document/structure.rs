//! Structural edits of worksheet coordinates and database ranges.

use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::layout::shift;

/// One logical column change. Indexes are zero based.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ColumnEdit {
    /// Insert a blank column before this index.
    Insert(u32),
    /// Remove the column at this index.
    Remove(u32),
    /// Reorder one column.
    Move {
        /// Original column.
        from: u32,
        /// Destination after detaching the column.
        to: u32,
    },
}

impl Edit {
    /// Shift columns and their database fields in one worksheet.
    ///
    /// # Errors
    /// Returns an error for an invalid index or a dependency that cannot be shifted.
    pub fn edit_logical_column(&mut self, sheet: &str, action: ColumnEdit) -> FamilyResult<()> {
        let bytes = shift::column(
            &self.candidate,
            sheet,
            action,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("column.logical", sheet, bytes)
    }

    /// Rename a worksheet together with its database ranges.
    ///
    /// # Errors
    /// Returns an error for an invalid name or a dependency that cannot be retargeted.
    pub fn rename_sheet(&mut self, sheet: &str, name: &str) -> FamilyResult<()> {
        let bytes = crate::advanced::copy_sheet(
            &self.candidate,
            sheet,
            name,
            None,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("sheet.rename", sheet, bytes)
    }
}
