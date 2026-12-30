//! Table formatting operations on a DOC package edit.

use super::{DeferredOpenState, Edit, Error, Result, body_text};

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Insert a main-story table before an ordinary paragraph,
    /// or append it with a trailing empty paragraph when `before` is absent.
    /// Missing cells in `data` are empty. With `TableValue::RowWidths`,
    /// `columns` is the maximum cell count across rows.
    ///
    /// # Errors
    ///
    /// Refuses adjacent tables, structural text, invalid dimensions, properties
    /// outside the row layout, and insertions with unmodeled dependencies.
    pub fn insert_table(
        &mut self,
        before: Option<litchi_core::Position>,
        rows: usize,
        columns: usize,
        data: &[Vec<&str>],
        values: &[body_text::TableValue],
    ) -> Result<()> {
        self.inner_mut()?
            .insert_table(before, rows, columns, data, values)
            .map_err(Error::from)
    }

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

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Remove a complete top-level main-story table from the current document.
    ///
    /// # Errors
    ///
    /// Refuses incomplete row marks, tracked text and anchored content that
    /// cannot be removed together with its records.
    pub fn remove_table(&mut self, table: &crate::Table) -> Result<()> {
        self.inner_mut()?
            .remove_table_rows(table.iter_rows().as_slice())
            .map_err(Error::from)
    }

    /// Remove a top-level main-story row, or its table if this is the last row.
    ///
    /// # Errors
    ///
    /// Returns the errors of [Self::remove_table] and refuses vertical merges.
    pub fn remove_table_row(&mut self, row: &crate::Row) -> Result<()> {
        self.inner_mut()?.remove_table_row(row).map_err(Error::from)
    }

    /// Insert a plain cell at the zero-based position in the selected row
    /// or every row when `row` is absent. The width is in twips. The following cell
    /// supplies the layout, or the last one when appending.
    ///
    /// # Errors
    ///
    /// Refuses invalid positions and sizes, merged or nested cells, tracked
    /// changes and dependencies that would be split by insertion.
    pub fn insert_table_cells(
        &mut self,
        table: &crate::Table,
        row: Option<litchi_core::Position>,
        position: litchi_core::Position,
        text: &str,
        width: i16,
    ) -> Result<()> {
        self.inner_mut()?
            .change_cells(table, row, position.get(), Some((text, width)))
            .map_err(Error::from)
    }

    /// Remove a cell from one row or the same column from every row
    /// when `row` is absent. Removing the only cell removes the row.
    ///
    /// # Errors
    ///
    /// Returns the errors of [Self::insert_table_cells] and refuses to
    /// remove anchored content without its records.
    pub fn remove_table_cells(
        &mut self,
        table: &crate::Table,
        row: Option<litchi_core::Position>,
        position: litchi_core::Position,
    ) -> Result<()> {
        self.inner_mut()?
            .change_cells(table, row, position.get(), None)
            .map_err(Error::from)
    }

    /// Insert a row before the zero-based position, or append at the row count.
    /// A new row inherits the following row's layout, or the last row's at
    /// the end. Supply a source row and empty `cells` to copy text and runs.
    /// Use the table and row of the current main story.
    ///
    /// # Errors
    ///
    /// Refuses invalid positions, structural cell text, nested or vertically
    /// merged templates and copies with dependencies that cannot be duplicated.
    pub fn insert_table_row(
        &mut self,
        table: &crate::Table,
        position: litchi_core::Position,
        copy: Option<&crate::Row>,
        cells: &[&str],
        values: &[body_text::TableValue],
    ) -> Result<()> {
        self.inner_mut()?
            .insert_table_row(table, position, copy, cells, values)
            .map_err(Error::from)
    }
}

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Move a main-story row before the zero-based row of the destination
    /// table, or append at its row count. Supply positions before detaching.
    ///
    /// # Errors
    ///
    /// Refuses invalid positions, split merges, incomplete rows, tracked
    /// changes and references that cannot travel with their text.
    pub fn move_table_row(
        &mut self,
        row: &crate::Row,
        destination: &crate::Table,
        gap: litchi_core::Position,
    ) -> Result<()> {
        self.inner_mut()?
            .move_table_row(row, destination, gap)
            .map_err(Error::from)
    }

    /// Exchange two main-story rows from the current document.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [Self::move_table_row].
    pub fn swap_table_rows(&mut self, first: &crate::Row, second: &crate::Row) -> Result<()> {
        self.inner_mut()?
            .swap_table_rows(first, second)
            .map_err(Error::from)
    }

    /// Copy a whole paragraph or table before another body block, or append it.
    /// The blocks must come from the current main story. A copy keeps fields,
    /// pictures, notes and comments. Named bookmarks stay on the original.
    ///
    /// # Errors
    ///
    /// Refuses a split reference or a block with dependent content that
    /// cannot be duplicated safely.
    pub fn copy_body_block(
        &mut self,
        source: &crate::StoryBlock,
        before: Option<&crate::StoryBlock>,
    ) -> Result<()> {
        self.copy_body_block_at_gap(source, before, false)
    }

    /// Place at a body gap, retaining whether the previous block was the anchor.
    #[doc(hidden)]
    pub fn copy_body_block_at_gap(
        &mut self,
        source: &crate::StoryBlock,
        before: Option<&crate::StoryBlock>,
        after_previous: bool,
    ) -> Result<()> {
        self.inner_mut()?
            .copy_body_block(source, before, after_previous)
            .map_err(Error::from)
    }

    /// Move a top-level table before a main-story block, or to the end
    /// when absent. An empty paragraph separates neighboring tables.
    ///
    /// # Errors
    ///
    /// Refuses incomplete tables, tracked changes and references that
    /// cannot be moved together with their text.
    pub fn move_table(
        &mut self,
        table: &crate::Table,
        before: Option<&crate::StoryBlock>,
    ) -> Result<()> {
        self.move_table_at_gap(table, before, false)
    }

    /// Place at a body gap, retaining whether the previous block was the anchor.
    #[doc(hidden)]
    pub fn move_table_at_gap(
        &mut self,
        table: &crate::Table,
        before: Option<&crate::StoryBlock>,
        after_previous: bool,
    ) -> Result<()> {
        self.inner_mut()?
            .move_table(table, before, after_previous)
            .map_err(Error::from)
    }

    /// Exchange two top-level main-story tables from the current document.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [Self::move_table].
    pub fn swap_tables(&mut self, first: &crate::Table, second: &crate::Table) -> Result<()> {
        self.inner_mut()?
            .swap_tables(first, second)
            .map_err(Error::from)
    }
}
