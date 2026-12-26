//! Report omitted workbook and worksheet content during batch export.

impl super::Node<'_> {
    pub(crate) fn dump_omits_pivots(&self) -> bool {
        use super::{Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.has_pivot_tables(),
            SheetHandle::Eager { sheet, .. } => sheet.has_pivot_tables(),
        }
        .unwrap_or(false)
    }

    pub(crate) fn dump_has_tables(&self) -> bool {
        use super::{Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.has_tables(),
            SheetHandle::Eager { sheet, .. } => sheet.has_tables(),
        }
        .unwrap_or(false)
    }

    /// Use the grid already pinned by the row walk, without reading the
    /// worksheet part again or expanding a column span into batch commands.
    pub(crate) fn dump_grid(
        &self,
    ) -> Option<(litchi_xlsx::Columns<'_>, litchi_xlsx::merge::Merges<'_>)> {
        use super::{GridInner, Item};
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        match &*sheet.grid.get()?.0 {
            GridInner::Source { grid, .. } => Some((grid.columns(), grid.merges())),
            GridInner::Eager(sheet) => Some((sheet.columns().ok()?, sheet.merges().ok()?)),
            GridInner::Prefix { .. } => None,
        }
    }

    pub(crate) fn dump_layout(&self) -> crate::Result<crate::Props<'static>> {
        use super::{Item, SheetHandle};
        use crate::{Key, Props};
        let mut props = Props::new();
        let Item::Sheet(sheet) = self.item() else {
            return Ok(props);
        };
        if !sheet.handle.is_grid() {
            return Ok(props);
        }
        let layout = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.sheet_layout()?,
            SheetHandle::Eager { sheet, .. } => sheet.sheet_layout()?,
        };
        if layout.right_to_left == Some(true) {
            props.push(Key::wire("direction"), "rtl");
        }
        if layout.gridlines == Some(false) {
            props.push(Key::wire("gridlines"), false);
        }
        if layout.headings == Some(false) {
            props.push(Key::wire("headings"), false);
        }
        for (entry, margin) in super::super::spec::print::LAYOUT[2..]
            .iter()
            .zip(layout.margins)
        {
            if let Some(value) = margin {
                props.push(Key::wire(entry.spec.name), value.inches());
            }
        }
        Ok(props)
    }

    pub(crate) fn dump_comments(
        &self,
    ) -> crate::Result<Option<litchi_xlsx::workbook::comments::Comments>> {
        use super::{Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return Ok(None);
        };
        if !sheet.handle.is_grid() {
            return Ok(None);
        }
        Ok(match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.comments()?,
            SheetHandle::Eager { sheet, .. } => sheet.comments()?,
        })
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
        use litchi_xlsx::{Address, Cell, Value};
        let super::Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let explicit = !table
            .columns
            .iter()
            .any(|c| c.name.contains(',') || c.heading() != c.name);
        if !explicit {
            for (i, c) in table.columns.iter().enumerate() {
                let col = area.start().column().get() + i as u32;
                let at = Address::at(area.start().row().get(), col).ok()?;
                if table.header_row_count == Some(0)
                    || !matches!(sheet.grid.get()?.view(at).ok()?.stored(),Some(Cell::Value(Value::Text(t))) if t.as_str()==c.heading())
                {
                    return None;
                }
            }
        }
        Some(explicit)
    }

    /// The totals functions of a table whose cells hold those totals.
    pub(crate) fn dump_table_totals(
        &self,
        table: &litchi_xlsx::Table,
        area: litchi_sheet::Rect,
    ) -> Option<Vec<Option<litchi_xlsx::TotalsRowFunction>>> {
        let super::Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let row = area.end().0 - 1;
        let mut totals = Vec::new();
        for (i, column) in table.columns.iter().enumerate() {
            let at = litchi_xlsx::Address::at(row, area.start().column().get() + i as u32).ok()?;
            let view = sheet.grid.get()?.view(at).ok()?;
            totals.push(column.totals_row_function.filter(|function| {
                litchi_xlsx::sheet::settings::holds_total(view.stored(), *function)
            }));
        }
        Some(totals)
    }

    pub(crate) fn dump_titles(
        &self,
    ) -> impl Iterator<Item = (usize, Option<litchi_xlsx::workbook::settings::SheetLayout>)> {
        super::defined_names(self.file())
            .iter()
            .filter(|n| n.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
            .map(|entry| {
                let Some(pos) = entry.local_sheet_id.map(|id| id as usize) else {
                    return (0, None);
                };
                let sheet = super::sheet_name(self.file(), pos);
                (
                    pos + 1,
                    litchi_xlsx::workbook::settings::SheetLayout::print_titles(
                        &entry.reference,
                        sheet,
                    )
                    .ok(),
                )
            })
    }
}
