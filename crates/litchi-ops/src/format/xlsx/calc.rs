//! The XLSX worksheet cells formula evaluation loads.

use litchi_core::sheet::CellValue;
use litchi_xlsx::formula::ResultRanges;
use litchi_xlsx::{Cell, Rect};

use super::Xlsx;
use super::node::SheetHandle;
use crate::Result;

/// Names and grid availability in the complete physical tab catalog.
pub(crate) fn catalog(file: &Xlsx) -> Result<Vec<(String, bool)>> {
    let mut entries = Vec::new();
    while let Some(sheet) = SheetHandle::at(file, entries.len())? {
        entries
            .try_reserve(1)
            .map_err(|source| crate::transaction::Error::Allocation { source })?;
        entries.push((sheet.name().to_owned(), sheet.is_grid()));
    }
    Ok(entries)
}

/// Visit every stored cell of the worksheet at `position` with zero-based
/// coordinates; a formula cell is [`CellValue::Formula`] with its text
/// (without `=`) and cached value. A chartsheet or a missing position has no
/// cells. Collect multi-cell result ranges in the same pass so a stored
/// follower cannot be mistaken for an independent literal.
pub(crate) fn cells(
    file: &Xlsx,
    position: usize,
    mut visit: impl FnMut(u32, u32, &CellValue) -> Result<()>,
) -> Result<Option<Box<ResultRanges>>> {
    let Some(handle) = SheetHandle::at(file, position)? else {
        return Ok(None);
    };
    if !handle.is_grid() {
        return Ok(None);
    }
    let mut ranges = Vec::new();
    let grid = file.0.owner.finish(|| handle.grid())?;
    for (at, cell) in grid.cells(Rect::ALL)? {
        visit(
            at.row().get(),
            at.column().get(),
            &super::sheet::convert_cell(cell),
        )?;
        if let Cell::Formula(formula) = cell
            && let Some(range) = formula.kind().result_range()
            && range != Rect::single(at)
        {
            ranges
                .try_reserve(1)
                .map_err(|source| crate::transaction::Error::Allocation { source })?;
            ranges.push(range);
        }
    }
    if ranges.is_empty() {
        Ok(None)
    } else {
        Ok(Some(Box::new(ResultRanges::new(ranges)?)))
    }
}
