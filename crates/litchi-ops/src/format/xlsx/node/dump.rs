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

    pub(crate) fn dump_pivot(
        &self,
    ) -> Option<(
        litchi_xlsx::Rect,
        Option<litchi_xlsx::Rect>,
        crate::Props<'static>,
    )> {
        use super::super::feature_write::pivot;
        use super::{Item, SheetHandle};
        use crate::node::Value;
        use crate::{Key, Props};
        use litchi_xlsx::Rect;
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let reports = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.pivot_reports(),
            SheetHandle::Eager { sheet, .. } => sheet.pivot_reports(),
        }
        .ok()?;
        let [r] = reports.as_slice() else {
            return None;
        };
        let t = &r.table;
        if r.custom_items
            || r.data_on_rows
            || !r.collapsed_fields.is_empty()
            || !r.displays_known
            || t.source_ref.is_none()
            || t.field_names.iter().any(|s| s.contains(','))
            || (!r.repeat_labels
                && !r.settings.merge_labels.unwrap_or(false)
                && !r.settings.blank_rows.unwrap_or(false)
                && r.selection == Default::default()
                && r.displays
                    .iter()
                    .all(|d| *d == litchi_xlsx::pivot::Display::Normal))
        {
            return None;
        }
        let area = Rect::from_a1(&t.location_ref).ok()?;
        let pages = t.filter_fields.len() as u32;
        let start = area.start();
        let anchor = litchi_xlsx::Address::at(
            start
                .row()
                .get()
                .checked_sub(pages + u32::from(pages > 0))?,
            start.column().get(),
        )
        .ok()?;
        let mut props = Props::new().with(Key::wire("position"), anchor.to_string());
        for (i, spec) in pivot::PROPS.iter().enumerate() {
            if !spec.access.add || spec.name == "grandTotals" {
                continue;
            }
            let name = Key::wire(spec.name);
            match pivot::value(r, i) {
                Some(Value::Text(v)) => props.push(name, v.into_owned()),
                Some(Value::Bool(v)) => props.push(name, v),
                Some(Value::Token(v)) => props.push(name, v),
                _ => continue,
            };
        }
        let pages = if pages == 0 {
            None
        } else {
            Some(
                Rect::new(
                    anchor,
                    anchor.row().get() + pages,
                    anchor.column().get() + 2,
                )
                .ok()?,
            )
        };
        Some((area, pages, props))
    }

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

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
