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

    #[cold]
    pub(crate) fn dump_pivot(
        &self,
    ) -> Option<(
        litchi_xlsx::Rect,
        Option<litchi_xlsx::Rect>,
        crate::Props<'static>,
        Vec<litchi_xlsx::pivot::PivotDataField>,
    )> {
        use super::super::feature_write::pivot;
        use super::{Item, SheetHandle};
        use crate::node::Value;
        use crate::{Key, Props};
        use litchi_xlsx::Rect;
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let report = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.replay_pivot(),
            SheetHandle::Eager { sheet, .. } => sheet.replay_pivot(),
        }
        .ok()??;
        let r = &report;
        let t = &r.table;
        if !r.uniform_sort()
            || r.custom_items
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
        Some((area, pages, props, report.table.data_fields))
    }

    /// Compare the complete sparse result, including absent intersections.
    /// Treat an explicit cell format as a reason to keep the saved grid.
    #[cold]
    pub(crate) fn same_pivot_output(
        &self,
        other: &Self,
        area: litchi_xlsx::Rect,
        pages: Option<litchi_xlsx::Rect>,
        fields: &[litchi_xlsx::pivot::PivotDataField],
    ) -> Option<()> {
        use super::{Item, SheetHandle};
        let (Item::Sheet(a), Item::Sheet(b)) = (self.item(), other.item()) else {
            return None;
        };
        let table = match &b.handle {
            SheetHandle::Source { sheet } => sheet.pivot_reports(),
            SheetHandle::Eager { sheet, .. } => sheet.pivot_reports(),
        }
        .ok()?
        .pop()?
        .table;
        if table.location_ref != area.a1()
            || !table
                .data_fields
                .iter()
                .map(|f| &f.display_name)
                .eq(fields.iter().map(|f| &f.display_name))
        {
            return None;
        }
        let a = a.grid().ok()?;
        let b = b.grid().ok()?;
        for range in [Some(area), pages].into_iter().flatten() {
            let mut actual = b.cells(range).ok()?;
            for (at, cell) in a.cells(range).ok()? {
                if actual.next() != Some((at, cell))
                    || a.format(at).ok()?.is_some()
                    || b.format(at).ok()?.is_some()
                {
                    return None;
                }
            }
            if actual.next().is_some() {
                return None;
            }
        }
        let inside = |m: &litchi_xlsx::Rect| area.contains(m.start());
        if !a
            .merges()
            .ok()?
            .filter(inside)
            .eq(b.merges().ok()?.filter(inside))
        {
            return None;
        }
        Some(())
    }

    /// The kinds of content the sheet stores besides its cells.
    pub(crate) fn dump_content_kinds(&self) -> Option<litchi_sheet::content::Content> {
        use super::{Item, SheetHandle};
        match self.item() {
            Item::Sheet(sheet) if sheet.handle.is_grid() => match &sheet.handle {
                SheetHandle::Source { sheet } => sheet.content(),
                SheetHandle::Eager { sheet, .. } => sheet.content(),
            }
            .ok(),
            _ => None,
        }
    }

    /// How many different merged ranges the worksheet has.
    pub(crate) fn dump_merge_count(&self) -> usize {
        let super::Item::Sheet(sheet) = self.item() else {
            return 0;
        };
        let merges = sheet.grid.get().and_then(|grid| grid.merges().ok());
        let ranges = merges.into_iter().flatten();
        ranges.collect::<std::collections::HashSet<_>>().len()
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

    /// The defined names of the workbook, built-in ones included.
    pub(crate) fn dump_names(&self) -> impl Iterator<Item = &str> {
        super::defined_names(self.file())
            .iter()
            .map(|entry| entry.name.as_ref())
    }
}
