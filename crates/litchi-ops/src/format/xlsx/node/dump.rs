//! Report omitted workbook and worksheet content during batch export.

impl super::Node<'_> {
    pub(crate) fn dump_omissions(&self) -> (bool, bool, bool) {
        use super::{GridInner, Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return (false, false, false);
        };
        if !sheet.handle.is_grid() {
            return (false, false, false);
        }
        let (tables, pivots) = match &sheet.handle {
            SheetHandle::Source { sheet } => (sheet.has_tables(), sheet.has_pivot_tables()),
            SheetHandle::Eager { sheet, .. } => (sheet.has_tables(), sheet.has_pivot_tables()),
        };
        // The row walk has already pinned the full grid. Checking that
        // snapshot avoids reopening the source for each sheet in a dump.
        let columns = sheet.grid.get().is_some_and(|grid| match &*grid.0 {
            GridInner::Source { grid, .. } => grid.columns().next().is_some(),
            GridInner::Eager(sheet) => sheet.columns().is_ok_and(|mut cols| cols.next().is_some()),
            GridInner::Prefix { .. } => false,
        });
        (tables.unwrap_or(false), columns, pivots.unwrap_or(false))
    }

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
