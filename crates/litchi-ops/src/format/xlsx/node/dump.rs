//! Report omitted workbook and worksheet content during batch export.

use litchi_sheet::formula::{Expr, text};
use litchi_sheet::names::{NameScope, NameTable};

/// The defined names of a workbook, as its formulas find them.
struct Bindings<'a> {
    sheets: &'a [String],
    table: NameTable,
}

impl Bindings<'_> {
    fn of(&self, expr: &Expr, scope: NameScope) -> Option<usize> {
        let sheet = |name: &str| {
            self.sheets
                .iter()
                .position(|s| s.eq_ignore_ascii_case(name))
        };
        self.table
            .node_binding(expr, scope, sheet)
            .map(|binding| binding.ordinal)
    }

    /// Visit the names in the cell formulas of `items`, with the sheet
    /// number and the path of each cell.
    fn each_use(&self, items: &[crate::BatchItem<'_>], visit: &mut dyn FnMut(usize, &str, usize)) {
        for item in items {
            let Some(path) = item.path.as_deref() else {
                continue;
            };
            let formula = item
                .props
                .as_ref()
                .and_then(|props| {
                    props
                        .get(crate::Key::wire("formula"))
                        .or_else(|| props.get(crate::Key::wire("arrayformula")))
                })
                .and_then(crate::PropValue::as_text);
            let sheet = path
                .strip_prefix("/sheet[")
                .and_then(|rest| rest.split_once(']')?.0.parse::<usize>().ok());
            if let (Some(sheet), Some(Ok(expr))) = (sheet, formula.map(text::parse)) {
                expr.walk(&mut |node| {
                    if let Some(name) = self.of(node, NameScope::Sheet(sheet - 1)) {
                        visit(sheet, path, name);
                    }
                });
            }
        }
    }
}

impl super::Node<'_> {
    pub(crate) fn dump_array(
        &self,
        omitted: &mut bool,
    ) -> crate::Result<Option<litchi_xlsx::Rect>> {
        use super::{CellSource, CellState, Item};
        use litchi_xlsx::{Cell, Rect, formula::Kind};
        let Some(CellState::Stored(Cell::Formula(f))) = self.cell_state()? else {
            return Ok(None);
        };
        if !matches!(f.kind(), Kind::Array { .. }) {
            return Ok(None);
        }
        if let Some(area) = f.kind().result_range()
            && let Item::Cell(cell) = self.item()
            && area.start() == cell.at
            && super::super::write::array::fits_dump(area, f.text())
            && let CellSource::Record { grid, .. } | CellSource::Grid(grid) = &cell.source
            && !grid.cells(Rect::single(cell.at))?.has_cell_metadata()
        {
            if area == Rect::single(cell.at) || f.cached().is_none() {
                return Ok(Some(area));
            }
            #[cfg(feature = "eval")]
            if crate::calc::array::plan(f.text(), area).is_some() {
                return Ok(Some(area));
            }
        }
        *omitted = true;
        Ok(None)
    }

    /// Merges and hyperlinks have their own commands. Project only local
    /// cell formatting, without scanning the merge list on each record.
    pub(crate) fn dump_format(&self) -> crate::Result<super::Format<'_>> {
        use super::{CELL_PROPS, CellProps, Format, Item, Props, Source};
        self.file().0.owner.finish(|| {
            let Item::Cell(cell) = self.item() else {
                return Ok(Format::empty());
            };
            let props = CellProps {
                file: self.file(),
                state: cell.state()?,
                format: cell.format()?,
                merge: None,
            };
            Ok(Format::new(
                CELL_PROPS,
                Source::Xlsx(Props::Cell(props, Default::default())),
            ))
        })
    }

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

    /// The merge editor refuses to discard a stored follower value.
    /// An empty cell with only a border or another style is harmless.
    pub(crate) fn dump_merge_allowed(&self, area: litchi_sheet::Rect) -> bool {
        let super::Item::Sheet(sheet) = self.item() else {
            return false;
        };
        sheet
            .grid
            .get()
            .and_then(|grid| grid.cells(area).ok())
            .is_some_and(|mut cells| {
                cells.all(|(at, cell)| at == area.start() || !super::has_content(cell))
            })
    }

    pub(crate) fn dump_omits_defaults(&self) -> bool {
        use super::{GridInner, Item};
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        let Some(grid) = sheet.grid.get() else {
            return false;
        };
        let d = match &*grid.0 {
            GridInner::Source { grid, .. } => grid.defaults(),
            GridInner::Eager(sheet) => sheet.defaults().ok().flatten(),
            GridInner::Prefix { .. } => None,
        };
        d.is_some_and(|d| {
            d.hidden()
                || d.width().is_some()
                || d.height().get() != 15.0
                || d.base_width() != 8
                || d.thick_top()
                || d.thick_bottom()
        })
    }

    #[inline(never)]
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
        for (name, value) in [
            ("protection.formatCells", layout.format_cells),
            ("protection.insertRows", layout.insert_rows),
            ("protection.sort", layout.sort),
            ("protection.autoFilter", layout.auto_filter),
        ] {
            if let Some(v) = value {
                props.push(Key::wire(name), v);
            }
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

    /// The notes by row and column.
    pub(crate) fn dump_comments(
        &self,
    ) -> crate::Result<Vec<litchi_xlsx::workbook::comments::Comment>> {
        use super::{Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return Ok(Vec::new());
        };
        if !sheet.handle.is_grid() {
            return Ok(Vec::new());
        }
        let notes = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.comments()?,
            SheetHandle::Eager { sheet, .. } => sheet.comments()?,
        };
        let notes = notes.into_iter().flat_map(|notes| notes.comments);
        let mut notes: Vec<_> = notes.map(|(_, note)| note).collect();
        litchi_core::private::sort_by_key(&mut notes, |note| {
            super::super::features::row_major(&note.cell_ref)
        });
        Ok(notes)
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

    /// The names a new workbook can take, each after those it refers to.
    /// Returns the others, by their position in the workbook.
    pub(crate) fn dump_names(
        &self,
        warnings: &mut Vec<crate::Error>,
        add: &mut dyn FnMut(usize, usize, crate::Props<'static>),
    ) -> Vec<usize> {
        use crate::{Code, Error, Key, Props};
        use litchi_sheet::formula::SheetScope;
        let names = super::defined_names(self.file());
        let mut unnamed = Vec::new();
        if names.is_empty() {
            return unnamed;
        }
        let bindings = self.name_bindings();
        let Bindings { sheets, table } = &bindings;
        // A simple alias has at most one outgoing edge. Walk chains
        // iteratively, publishing each dependency before its users.
        let mut done = vec![None; names.len()];
        let mut chain = Vec::new();
        let mut omitted = std::collections::HashSet::new();
        for mut i in 0..names.len() {
            if done[i].is_some() || table.entries()[i].builtin.is_some() {
                continue;
            }
            let valid = loop {
                if let Some(result) = done[i] {
                    break result;
                }
                done[i] = Some(false);
                chain.push(i);
                let n = &names[i];
                let b = &table.entries()[i];
                if !super::super::names::valid_name(&n.name)
                    || n.hidden
                    || b.kind.is_procedure()
                    || !table.unique(i)
                    || b.builtin.is_some()
                    || n.local_sheet_id.is_some_and(|id| {
                        sheets
                            .get(id as usize)
                            .is_none_or(|s| s.eq_ignore_ascii_case("workbook"))
                    })
                {
                    break false;
                }
                let Ok(expr) = text::parse(&n.reference) else {
                    break false;
                };
                match &expr {
                    Expr::Number(_) | Expr::Bool(_) | Expr::Text(_) => break true,
                    Expr::Reference(r) => {
                        break matches!(r.scope, SheetScope::Local | SheetScope::Sheet(_));
                    },
                    Expr::Name(_) => {
                        let Some(target) =
                            bindings.of(&expr, NameScope::Sheet(b.scope.formula_sheet()))
                        else {
                            break false;
                        };
                        i = target;
                    },
                    _ => break false,
                }
            };
            while let Some(i) = chain.pop() {
                let n = &names[i];
                done[i] = Some(valid);
                if !valid {
                    unnamed.push(i);
                    if omitted.insert(n.local_sheet_id) {
                        warnings.push(Error::new(Code::UnsupportedProperty,format!("dump skipped cyclic or unsupported named ranges starting at /namedrange[{}] ({})",i+1,n.name)));
                    }

                    continue;
                }
                let mut props = Props::new()
                    .with(Key::wire("name"), n.name.clone())
                    .with(Key::wire("ref"), n.reference.clone());
                if let Some(pos) = n.local_sheet_id {
                    props.push(Key::wire("scope"), sheets[pos as usize].clone());
                }
                if let Some(comment) = &n.comment {
                    props.push(Key::wire("comment"), comment.clone());
                }
                add(n.local_sheet_id.map_or(0, |i| i as usize + 1), i, props);
            }
        }
        unnamed
    }

    fn name_bindings(&self) -> Bindings<'_> {
        let mut table = NameTable::default();
        for (i, name) in super::defined_names(self.file()).iter().enumerate() {
            table.push_binding(name.binding(i));
        }
        Bindings {
            sheets: self.file().names(),
            table,
        }
    }

    /// Which defined names the formulas of `items` need, also through others.
    #[cold]
    pub(crate) fn dump_name_uses(&self, items: &[crate::BatchItem<'_>]) -> Vec<bool> {
        let names = super::defined_names(self.file());
        let mut used = vec![false; names.len()];
        if names.is_empty() {
            return used;
        }
        let bindings = self.name_bindings();
        bindings.each_use(items, &mut |_, _, mut name| {
            // A name that a dump writes refers to at most one other.
            while !std::mem::replace(&mut used[name], true) {
                let scope = bindings.table.entries()[name].scope.formula_sheet();
                let next = text::parse(&names[name].reference)
                    .ok()
                    .and_then(|expr| bindings.of(&expr, NameScope::Sheet(scope)));
                let Some(next) = next else { break };
                name = next;
            }
        });
        used
    }

    /// Warn about the first formula of each sheet that needs an omitted name.
    pub(crate) fn dump_name_gaps(
        &self,
        items: &[crate::BatchItem<'_>],
        omitted: &[usize],
        warnings: &mut Vec<crate::Error>,
    ) {
        if omitted.is_empty() {
            return;
        }
        let names = super::defined_names(self.file());
        let mut warned = std::collections::HashSet::new();
        let mut warn = |sheet: usize, path: &str, name: usize| {
            if omitted.contains(&name) && warned.insert(sheet) {
                warnings.push(crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    format!(
                        "formula at {path} depends on omitted name {}",
                        names[name].name
                    ),
                ));
            }
        };
        self.name_bindings().each_use(items, &mut warn);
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

impl super::Xlsx {
    /// Compare the original sparse records with the proposed replay. Missing
    /// caches have no value to preserve, even on an uncached array anchor.
    pub(crate) fn same_array_values(
        &self,
        copy: &Self,
        checks: &[(usize, litchi_xlsx::Rect)],
    ) -> crate::Result<bool> {
        use litchi_xlsx::Cell;
        fn value(cell: &Cell) -> Option<&litchi_xlsx::Value> {
            match cell {
                Cell::Formula(f) => f.cached().map(|cache| cache.value()),
                Cell::Value(v) => Some(v),
                _ => None,
            }
        }
        for group in checks.chunk_by(|a, b| a.0 == b.0) {
            let sheet = group[0].0 - 1;
            let Some(original) = super::SheetHandle::at(self, sheet)? else {
                return Ok(false);
            };
            let Some(after) = super::SheetHandle::at(copy, sheet)? else {
                return Ok(false);
            };
            let original = original.grid()?;
            let after = after.grid()?;
            for &(_, area) in group {
                for (at, cell) in original.cells(area)? {
                    if let Some(expected) = value(cell)
                        && after.record(at)?.and_then(value) != Some(expected)
                    {
                        return Ok(false);
                    }
                }
            }
        }
        Ok(true)
    }
}
