//! Report omitted workbook and worksheet content during batch export.

impl super::Node<'_> {
    pub(crate) fn dump_omissions(&self) -> (bool, bool) {
        use super::{GridInner, Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return (false, false);
        };
        if !sheet.handle.is_grid() {
            return (false, false);
        }
        let tables = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.has_tables(),
            SheetHandle::Eager { sheet, .. } => sheet.has_tables(),
        };
        // The row walk has already pinned the full grid. Checking that
        // snapshot avoids reopening the source for each sheet in a dump.
        let columns = sheet.grid.get().is_some_and(|grid| match &*grid.0 {
            GridInner::Source { grid, .. } => grid.columns().next().is_some(),
            GridInner::Eager(sheet) => sheet.columns().is_ok_and(|mut cols| cols.next().is_some()),
            GridInner::Prefix { .. } => false,
        });
        (tables.unwrap_or(false), columns)
    }

    pub(crate) fn dump_table_parts(
        &self,
    ) -> crate::Result<Vec<litchi_xlsx::workbook::worksheet::TablePart>> {
        match self.item() {
            super::Item::Sheet(sheet) => sheet.handle.tables(),
            _ => Ok(Vec::new()),
        }
    }

    // A heading with a comma or a line break cannot be sent in a
    // comma-separated list. Reuse the cell values that replay installs before the table.
    pub(crate) fn dump_table_columns(
        &self,
        table: &litchi_xlsx::Table,
        area: litchi_sheet::Rect,
    ) -> Option<bool> {
        use litchi_xlsx::{Address, Cell, TotalsRowFunction, Value};
        let super::Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let explicit = !table
            .columns
            .iter()
            .any(|c| c.name.contains(',') || c.heading() != c.name);
        for (i, c) in table.columns.iter().enumerate() {
            let col = area.start().column().get() + i as u32;
            if !explicit {
                let at = Address::at(area.start().row().get(), col).ok()?;
                if table.header_row_count == Some(0)
                    || !matches!(sheet.grid.get()?.view(at).ok()?.stored(),Some(Cell::Value(Value::Text(t))) if t.as_str()==c.heading())
                {
                    return None;
                }
            }
            if c.totals_row_function == Some(TotalsRowFunction::Custom) {
                let at = Address::at(area.end().0 - 1, col).ok()?;
                if !matches!(
                    sheet.grid.get()?.view(at).ok()?.stored(),
                    Some(Cell::Formula(_))
                ) {
                    return None;
                }
            }
        }
        Some(explicit)
    }

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
