//! The column names of a table whose header row moved or returned.
//!
//! The header cells and the column names must agree, or Excel repairs the
//! file. Cells in a new place name the columns. In the old place the names
//! return to the cells, but only to cells that are free.

use super::{Cell, Error, Result, SemanticLimits, part_edit_options, unsupported, xlsx};
use litchi_xlsx::Cell as Stored;

#[inline(never)]
fn stored(grid: &xlsx::Worksheet, at: Cell) -> Result<Option<&Stored>> {
    Ok(grid.cell(at)?.stored())
}

/// The text a header cell shows; empty for a cell without content.
pub(super) fn shown(grid: &xlsx::Worksheet, at: Cell, date_1904: bool) -> Result<String> {
    let Some(cell) = stored(grid, at)? else {
        return Ok(String::new());
    };
    let format = grid.style(at)?.map(|s| s.format()).transpose()?;
    let code = crate::view::sheet::display::xlsx(format.as_ref());
    let value = crate::format::xlsx::sheet::cached_value(cell, code, date_1904);
    Ok(litchi_sheet::number_format::display(&value, code, date_1904).to_string())
}

/// Make the header cells and the column names of a table agree. `returned`
/// tells that the header row became visible where it was; otherwise it lies
/// over other cells than before. `key` is the property that asked for it.
/// Returns the changed package and what its patch retains.
#[cold]
pub(in crate::format::xlsx) fn follow(
    base: &xlsx::Package,
    (sheet, index): (usize, usize),
    returned: bool,
    key: &str,
    limits: &SemanticLimits,
) -> Result<Option<(xlsx::Package, usize)>> {
    let book = base.workbook_ref();
    let date_1904 = book.date_system() == xlsx::DateSystem::Excel1904;
    let missing = || super::invalid(key, "missing table definition");
    let grid = book.sheet(sheet)?.ok_or_else(missing)?;
    let tables = grid.tables()?;
    let table = tables.get(index).ok_or_else(missing)?.table();
    let start = table.range()?.start();
    let mut names = Vec::with_capacity(table.columns.len());
    let mut cells = Vec::with_capacity(table.columns.len());
    for (offset, column) in (0..).zip(&table.columns) {
        let at =
            Cell::at(start.row().get(), start.column().get() + offset).map_err(|_| missing())?;
        let text = shown(&grid, at, date_1904)?;
        let formula = match stored(&grid, at)? {
            Some(Stored::Formula(formula)) => Some(formula.cached().is_some()),
            _ => None,
        };
        let name = if returned {
            let name = column.heading();
            if formula.is_some() || !text.is_empty() && text != name {
                return Err(unsupported(
                    key,
                    &format!(
                        "cell {at} holds other data than the column name '{name}'; \
                         move it before the header row returns"
                    ),
                ));
            }
            name
        } else {
            if formula == Some(false) {
                return Err(unsupported(
                    key,
                    "a header cell holds a formula without a calculated value",
                ));
            }
            text
        };
        names.push((name, None));
        cells.push(at);
    }
    let refused = |error: xlsx::Error| match &error {
        xlsx::Error::Refused(refusal) => unsupported(key, refusal.reason()),
        _ => Error::from(error),
    };
    if !returned {
        xlsx::sheet::settings::complete_columns(&mut names).map_err(refused)?;
    }
    let names: Vec<_> = names.into_iter().map(|(name, _)| name).collect();
    let options = || part_edit_options(base, limits.max_snapshot_bytes());
    let commit = base
        .rename_table_columns(sheet, index, &names, options())
        .map_err(refused)?;
    let mut changed = commit.diagnostics().changed();
    let mut size = commit.patch().retained_bytes();
    let named = commit.into_package();
    let mut edit = named.edit_with_options(options())?;
    let mut target = edit.sheet(sheet)?.ok_or_else(missing)?;
    let mut write = false;
    for (at, name) in cells.into_iter().zip(names) {
        // Rich text that already matches keeps its runs.
        if !matches!(stored(&grid, at)?,
            Some(Stored::Value(xlsx::Value::Text(text))) if *text.as_str() == name)
        {
            target.set(at, xlsx::Content::from(name.as_str()))?;
            write = true;
        }
    }
    if !write {
        return Ok(changed.then_some((named, size)));
    }
    let commit = edit.commit().map_err(refused)?;
    changed |= commit.diagnostics().changed();
    size = size.saturating_add(commit.patch().retained_bytes());
    Ok(changed.then(|| (commit.into_package(), size)))
}
