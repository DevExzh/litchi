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

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
