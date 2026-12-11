//! Table expansion utilities for handling repeated cells and rows.
//!
//! ODF files can have cells and rows marked as "repeated" for efficiency.
//! This module provides utilities to expand these repeated elements into
//! their full representation.

use super::table::{Table, TableCell, TableRow};
use litchi_core::{Error, Resource, ResourceLimit, Result};
use litchi_odf_common::{SemanticLimitKind, SemanticLimits};

const MAX_EXPANDED_ITEMS: usize = 1_000_000;

#[derive(Default)]
struct ExpansionBudget {
    items: usize,
    text_bytes: usize,
    model_bytes: usize,
}

impl ExpansionBudget {
    fn charge(&mut self, count: usize, text: usize, model: usize) -> Result<()> {
        self.items = self.items.saturating_add(count);
        if self.items > MAX_EXPANDED_ITEMS {
            return Err(ResourceLimit {
                resource: Resource::Objects,
                observed: self.items as u64,
                limit: MAX_EXPANDED_ITEMS as u64,
                scope: "ODT expanded table rows and cells".into(),
            }
            .into());
        }
        self.text_bytes = self.text_bytes.saturating_add(count.saturating_mul(text));
        self.model_bytes = self.model_bytes.saturating_add(count.saturating_mul(model));
        SemanticLimits::DEFAULT.check_core(SemanticLimitKind::TextBytes, self.text_bytes)?;
        SemanticLimits::DEFAULT.check_core(SemanticLimitKind::ContentBytes, self.model_bytes)
    }
}

/// Utilities for expanding repeated table elements
pub struct TableExpander;

impl TableExpander {
    /// Expand a table by resolving all repeated cells and rows.
    ///
    /// In ODF files, cells and rows can have `table:number-columns-repeated` and
    /// `table:number-rows-repeated` attributes to indicate repetition. This method
    /// expands all such repetitions into explicit cells and rows.
    ///
    /// # Arguments
    ///
    /// * `table` - The table to expand
    ///
    /// # Returns
    ///
    /// A new `Table` with all repetitions expanded
    ///
    /// # Example
    ///
    /// ```no_run
    /// use litchi_odt::elements::table_expansion::TableExpander;
    /// use litchi_odt::elements::table::Table;
    ///
    /// let table = Table::new();
    /// // ... populate table with repeated cells/rows ...
    ///
    /// let expanded = TableExpander::expand_table(&table).unwrap();
    /// ```
    pub fn expand_table(table: &Table) -> Result<Table> {
        Self::expand(table, &mut ExpansionBudget::default())
    }

    fn expand(table: &Table, budget: &mut ExpansionBudget) -> Result<Table> {
        let mut expanded_table = Table::try_new()?;

        // Copy table metadata
        if let Some(name) = table.name() {
            expanded_table.try_set_name(name)?;
        }
        if let Some(style) = table.style_name() {
            expanded_table.try_set_style_name(style)?;
        }

        for row in table.rows()? {
            let rows = Self::repeat(row.try_repeat_count()?)?;
            budget.charge(
                rows,
                row.style_name().map_or(0, str::len),
                size_of::<TableRow>(),
            )?;
            let mut cells = Vec::new();
            for cell in row.cells()? {
                let columns = Self::repeat(cell.try_repeat_count()?)?;
                let text = cell.text()?;
                let bytes = text
                    .len()
                    .saturating_add(cell.style_name().map_or(0, str::len))
                    .saturating_add(cell.formula().map_or(0, str::len));
                budget.charge(rows.saturating_mul(columns), bytes, size_of::<TableCell>())?;
                cells.try_reserve(1).map_err(|source| Error::Allocation {
                    resource: "ODT expanded row plan",
                    source,
                })?;
                cells.push((cell, columns, text));
            }
            for _ in 0..rows {
                let mut expanded_row = TableRow::try_new()?;
                if let Some(style) = row.style_name() {
                    expanded_row.try_set_style_name(style)?;
                }
                for (cell, columns, text) in &cells {
                    for _ in 0..*columns {
                        expanded_row.try_add_cell(Self::clone_cell(cell, text)?)?;
                    }
                }
                expanded_table.try_add_row(expanded_row)?;
            }
        }
        Ok(expanded_table)
    }

    fn repeat(count: usize) -> Result<usize> {
        if count == 0 {
            return Err(Error::InvalidFormat(
                "ODT table repetition must be positive".into(),
            ));
        }
        Ok(count)
    }

    /// Clone a cell with all its properties.
    ///
    /// # Arguments
    ///
    /// * `cell` - The cell to clone
    ///
    /// # Returns
    ///
    /// A new `TableCell` with the same properties
    fn clone_cell(cell: &TableCell, text: &str) -> Result<TableCell> {
        let mut new_cell = TableCell::try_new()?;

        // Copy text content
        new_cell.try_set_text(text)?;

        // Copy formula
        if let Some(formula) = cell.formula() {
            new_cell.try_set_formula(formula)?;
        }

        // Copy style
        if let Some(style) = cell.style_name() {
            new_cell.try_set_style_name(style)?;
        }

        // Copy span attributes (but not if they're from repetition)
        if cell.colspan() > 1 {
            new_cell.try_set_colspan(cell.colspan())?;
        }
        if cell.rowspan() > 1 {
            new_cell.try_set_rowspan(cell.rowspan())?;
        }

        Ok(new_cell)
    }

    /// Expand tables in-place, modifying the vector.
    ///
    /// This is a convenience method for expanding multiple tables.
    ///
    /// # Arguments
    ///
    /// * `tables` - Vector of tables to expand
    ///
    /// # Returns
    ///
    /// A new vector of expanded tables
    pub fn expand_tables(tables: Vec<Table>) -> Result<Vec<Table>> {
        let mut expanded_tables = Vec::new();
        expanded_tables
            .try_reserve_exact(tables.len())
            .map_err(|source| Error::Allocation {
                resource: "ODT expanded tables",
                source,
            })?;

        let mut budget = ExpansionBudget::default();
        for table in tables {
            expanded_tables.push(Self::expand(&table, &mut budget)?);
        }

        Ok(expanded_tables)
    }
}

/// Extension trait for Table to add expansion methods
#[allow(dead_code)] // Library API extension trait
pub trait TableExpansionExt {
    /// Expand this table by resolving all repeated cells and rows.
    fn expand(&self) -> Result<Table>;
}

impl TableExpansionExt for Table {
    fn expand(&self) -> Result<Table> {
        TableExpander::expand_table(self)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn repeated_row_and_column_counts_charge_each_copy_of_cell_text() {
        let mut table = Table::new();
        let mut row = TableRow::new();
        let mut cell = TableCell::new();
        cell.set_text(&"a".repeat(4096));
        cell.set_repeat_count(65);
        row.add_cell(cell);
        row.set_repeat_count(65);
        table.add_row(row);
        assert!(matches!(
            TableExpander::expand_table(&table),
            Err(Error::ResourceLimit(_))
        ));
    }
}
