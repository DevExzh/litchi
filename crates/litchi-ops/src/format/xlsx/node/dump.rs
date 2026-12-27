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
            let Some(sheet) = path
                .strip_prefix("/sheet[")
                .and_then(|s| s.split_once(']')?.0.parse::<usize>().ok())
            else {
                continue;
            };
            let Some(props) = &item.props else { continue };
            for (key, value) in props.iter() {
                if key.as_str() != "formula" && !key.as_str().ends_with(".formula") {
                    continue;
                }
                if let Some(Ok(expr)) = value.as_text().map(text::parse) {
                    expr.walk(&mut |node| {
                        if let Some(name) = self.of(node, NameScope::Sheet(sheet - 1)) {
                            if let Some((at, _)) = key.as_str().split_once('.') {
                                visit(sheet, &format!("{path}/{at}"), name);
                            } else {
                                visit(sheet, path, name);
                            }
                        }
                    });
                }
            }
        }
    }
}

impl super::Node<'_> {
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

    /// The names a new workbook can take, each after those it refers to.
    /// Returns the others, by their position in the workbook.
    pub(crate) fn dump_names(
        &self,
        warnings: &mut Vec<crate::Error>,
        managed: &std::collections::HashSet<(usize, bool)>,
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
        use litchi_sheet::names::BuiltinName;
        for (i, entry) in table.entries().iter().enumerate() {
            if let Some(id) = names[i].local_sheet_id
                && let Some(builtin @ (BuiltinName::PrintArea | BuiltinName::PrintTitles)) =
                    entry.builtin
            {
                done[i] =
                    Some(managed.contains(&(id as usize + 1, builtin == BuiltinName::PrintArea)));
            }
        }
        for mut i in 0..names.len() {
            if done[i].is_some() {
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
                    || b.kind.is_procedure()
                    || !table.unique(i)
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
                    Expr::Number(_)
                    | Expr::Bool(_)
                    | Expr::Text(_)
                    | Expr::Error(_)
                    | Expr::Array(_) => break true,
                    Expr::Reference(r) => {
                        break matches!(
                            r.scope,
                            SheetScope::Local | SheetScope::Sheet(_) | SheetScope::Span(..)
                        );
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
                if n.hidden {
                    props.push(Key::wire("hidden"), true);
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
