//! Worksheet pivot views and their cache links.

use super::{PivotTable, Result, Worksheet};

impl Worksheet {
    // -- Pivot tables --

    /// Add a fully assembled pivot table.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_pivot_table(&mut self, pt: PivotTable) -> Result<()> {
        self.ensure_authored("add_pivot_table")?;
        self.pivot_tables.push(pt);
        Ok(())
    }

    pub(crate) fn check_pivot_cache_links(
        &mut self,
        mut keep: impl FnMut(&PivotTable) -> Result<bool>,
    ) -> Result<()> {
        for table in std::mem::take(&mut self.pivot_tables) {
            if keep(&table)? {
                self.pivot_tables.push(table);
            } else {
                self.unreadable_pivot_cache_links += 1;
            }
        }
        Ok(())
    }

    /// Number of parsed views omitted because their own cache or link was unreadable.
    #[must_use]
    pub fn unreadable_pivot_cache_links(&self) -> usize {
        self.unreadable_pivot_cache_links
    }

    /// Number of SXVIEW headers read on this worksheet, including views the
    /// reader could not retain because their view records or cache were unreadable.
    #[must_use]
    pub fn source_pivot_table_count(&self) -> usize {
        self.source_pivot_table_count
    }

    /// All pivot tables in this worksheet.
    #[must_use]
    pub fn pivot_tables(&self) -> &[PivotTable] {
        &self.pivot_tables
    }

    /// Finds a `PivotTable` by its SXVIEW table name.
    #[must_use]
    pub fn pivot_table(&self, name: &str) -> Option<&PivotTable> {
        self.pivot_tables
            .iter()
            .find(|table| table.view.name == name)
    }
}
