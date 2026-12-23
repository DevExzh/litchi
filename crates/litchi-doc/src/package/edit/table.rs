//! Table formatting operations on a DOC package edit.

use super::{DeferredOpenState, Edit, Error, Result, body_text};

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Format one top-level main-story row or one zero-based cell in it.
    /// Use the row read from the current document. The row's end position
    /// identifies its mark in the staged text. Undo uses exact snapshots.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous property lists, shared row marks, oversized or
    /// complex rows, tracked changes and invalid properties or columns.
    pub fn set_row_values(
        &mut self,
        row: &crate::Row,
        column: Option<u8>,
        values: &[body_text::TableValue],
    ) -> Result<()> {
        self.inner_mut()?
            .set_rows(std::slice::from_ref(row), column, values)
            .map_err(Error::from)
    }

    /// Format every row of a top-level main-story table in one operation.
    /// Use the table from the current document. Undo uses exact snapshots.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::set_row_values`] if any row cannot
    /// accept the properties. No row is changed on error.
    pub fn set_table_values(
        &mut self,
        table: &crate::Table,
        values: &[body_text::TableValue],
    ) -> Result<()> {
        self.inner_mut()?
            .set_rows(table.iter_rows().as_slice(), None, values)
            .map_err(Error::from)
    }
}
