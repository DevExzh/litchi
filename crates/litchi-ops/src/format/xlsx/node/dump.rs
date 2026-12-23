//! Report omitted workbook and worksheet content during batch export.

impl super::Node<'_> {
    pub(crate) fn dump_omissions(&self) -> (bool, bool) {
        use super::{Item, SheetHandle};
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
        let columns = sheet
            .grid()
            .and_then(|grid| grid.columns())
            .is_ok_and(|mut cols| cols.next().is_some());
        (tables.unwrap_or(false), columns)
    }

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
