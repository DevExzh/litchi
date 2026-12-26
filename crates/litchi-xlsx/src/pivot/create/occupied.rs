//! Keep a report from covering anything else on its worksheet.

use super::{Source, unsupported};
use crate::cell::Cell;
use crate::merge::overlaps;
use crate::{Address, Error, Rect, Result, Worksheet};

/// Refuse a report over cells that hold anything but the report `index` of
/// the sheet, which covers the areas `old`. The cells between the report
/// filters and the table are free.
pub(in crate::pivot) fn ensure_empty(
    target: &Worksheet,
    source: &Source,
    areas: &[Rect],
    old: &[Rect],
    index: Option<usize>,
) -> Result<()> {
    // The first cell of the output that something else needs.
    let shared = |other: Rect| -> Result<()> {
        let Some(area) = areas.iter().find(|area| overlaps(**area, other)) else {
            return Ok(());
        };
        let (a, b) = (area.start(), other.start());
        Err(Error::PivotOccupied(Address::at(
            a.row().get().max(b.row().get()),
            a.column().get().max(b.column().get()),
        )?))
    };
    if target.position() == source.sheet.position() {
        shared(source.area)?;
    }
    for area in areas {
        for (at, cell) in target.cells(*area)? {
            if !matches!(cell, Cell::Empty) && !old.iter().any(|area| area.contains(at)) {
                return Err(Error::PivotOccupied(at));
            }
        }
    }
    for range in target.merges()? {
        shared(range)?;
    }
    for table in target.tables()? {
        shared(table.table().range()?)?;
    }
    for (i, report) in target.pivot_reports()?.iter().enumerate() {
        if index == Some(i) {
            continue;
        }
        if report.settings.layout.is_none() {
            return Err(unsupported(
                "position",
                "cannot determine pivot filter area",
            ));
        }
        let rect = Rect::from_a1(&report.table.location_ref)?;
        let filters = report.table.filter_fields.len() as u32;
        let first =
            rect.start()
                .row()
                .get()
                .saturating_sub(if filters == 0 { 0 } else { filters + 1 });
        let left = rect.start().column().get();
        let width = rect.columns().max(if filters == 0 { 1 } else { 2 });
        shared(Rect::at(first, left, rect.end().0, left + width)?)?;
    }
    Ok(())
}

/// Refuse a source in the old report, which the new one replaces.
pub(in crate::pivot) fn ensure_apart(
    target: &Worksheet,
    source: &Source,
    old: &[Rect],
) -> Result<()> {
    if target.position() == source.sheet.position()
        && old.iter().any(|area| overlaps(*area, source.area))
    {
        return Err(super::bad(
            "source",
            "the source overlaps the report, which is written again",
        ));
    }
    Ok(())
}

/// Refuse to write to a protected worksheet.
pub(in crate::pivot) fn ensure_unlocked(target: &Worksheet) -> Result<()> {
    let locked = target
        .protection()?
        .sheet_protection()
        .is_some_and(|p| p.sheet_locked());
    if locked {
        return Err(unsupported(
            "source",
            "a pivot on a protected worksheet cannot be written",
        ));
    }
    Ok(())
}
