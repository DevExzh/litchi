//! Sweep the stored cells and merge boundaries in row order. Empty bands
//! and covered rectangles take one XML run regardless of their area.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::io::Write;

use super::{
    cells::{CellRun, Cells, span_attrs},
    names,
    styles::{Styles, width_twips},
};
use crate::shared::odf::xml::escaped;
use crate::sheet::model::*;
use crate::{Category, Error, FileFormat, Location, Reason, Result, report::Recorder};

pub(super) fn write_table(
    sink: &mut dyn Write,
    model: Cells<'_>,
    sheet: &Sheet,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let columns = columns(sheet);
    let mut out = opening(&model, sheet, &columns);
    let send = |sink: &mut dyn Write, s: &str| {
        sink.write_all(s.as_bytes())
            .map_err(|e| Error::write(FileFormat::Ods, litchi_core::Error::Io(e)))
    };
    send(sink, &out)?;
    let mut next = rows(&model, sheet, &columns);
    while next(&mut out, rec)? {
        send(sink, &out)?;
    }
    out.clear();
    names::write_names(&mut out, model.book, NameScope::Sheet(model.sheet), rec)?;
    out.push_str("</table:table>");
    send(sink, &out)
}

pub(super) fn opening(model: &Cells<'_>, sheet: &Sheet, columns: &[ColumnSpan]) -> String {
    let mut out = format!(r#"<table:table table:name="{}""#, escaped(&sheet.name));
    if sheet.visibility != Visibility::Visible {
        out.push_str(r#" table:style-name="hidden""#);
    }
    if let Some(ranges) = names::print_ranges(model.book, model.sheet) {
        let _ = write!(out, r#" table:print-ranges="{}""#, escaped(&ranges));
    }
    out.push('>');
    let mut first = 0;
    for col in columns {
        out.push_str("<table:table-column");
        repeat_attr(&mut out, "columns", col.end - first);
        if let Some(width) = col.width.filter(|w| width_twips(*w) != 0) {
            let _ = write!(out, r#" table:style-name="co{}""#, width_twips(width));
        }
        if col.hidden || col.width == Some(0.) {
            out.push_str(r#" table:visibility="collapse""#);
        }
        default_style(&mut out, model.styles, col.xf);
        out.push_str("/>");
        first = col.end;
    }
    out
}

/// Each invocation writes a single physical row, including its repeat count.
pub(super) fn rows<'a>(
    model: &'a Cells<'a>,
    sheet: &'a Sheet,
    columns: &'a [ColumnSpan],
) -> impl FnMut(&mut String, &mut Recorder<'_>) -> Result<bool> + 'a {
    // Calc can apply a row's default cell style to unstyled cells in the
    // preceding row. Use column inheritance only on sheets without row defaults.
    let column_defaults = if sheet.rows.values().any(|info| info.xf.is_some()) {
        &[]
    } else {
        columns
    };
    let mut starts = sheet.merges.clone();
    starts.sort_unstable();
    let mut bounds = BTreeSet::from([0, 1]);
    for r in &starts {
        bounds.extend([
            r.first_row,
            r.first_row.saturating_add(1),
            r.last_row.saturating_add(1),
        ]);
    }
    let mut previous = None;
    for (&row, &info) in &sheet.rows {
        if previous != Some((row, info)) {
            bounds.insert(row);
        }
        if let Some((next, _)) = previous
            && next != row
        {
            bounds.insert(next);
        }
        previous = Some((row.saturating_add(1), info));
    }
    if let Some((next, _)) = previous {
        bounds.insert(next);
    }
    let mut starts = starts.into_iter().peekable();
    let mut active = BTreeMap::<u32, Range>::new();
    let mut ends = BTreeSet::new();
    let mut bounds = bounds.into_iter().peekable();
    let mut cells = sheet.cells.as_slice();
    let mut row = 0;
    move |out, rec| {
        while let Some(&(end, col)) = ends.first() {
            if end > row {
                break;
            }
            active.remove(&col);
            ends.pop_first();
        }
        while let Some(r) = starts.next_if(|r| r.first_row == row) {
            if covered_value(&sheet.cells, &r)
                || r.first_column > r.last_column
                || r.first_row > r.last_row
                || active
                    .range(..=r.last_column)
                    .next_back()
                    .is_some_and(|(_, other)| other.last_column >= r.first_column)
            {
                rec.dropped(
                    Category::Merges,
                    Location::Sheet { sheet: model.sheet },
                    Reason::UnreadableSource,
                )?;
            } else {
                active.insert(r.first_column, r);
                ends.insert((r.last_row.saturating_add(1), r.first_column));
                rec.converted(Category::Merges, 1);
            }
        }
        while bounds.next_if(|v| *v <= row).is_some() {}
        let count = cells.partition_point(|c| c.row == row);
        let (this_row, rest) = cells.split_at(count);
        cells = rest;
        let boundary = bounds
            .peek()
            .copied()
            .into_iter()
            .chain(cells.first().map(|c| c.row))
            .min();
        let next = if this_row.is_empty() {
            boundary
        } else {
            let mut end = row + 1;
            if this_row
                .iter()
                .all(|c| c.value == Value::Blank && c.formula.is_none())
            {
                // Identically styled stored blanks are also row runs. Stop at
                // changes to the row properties or the active merged ranges.
                let stop = bounds.peek().copied().unwrap_or(u32::MAX);
                while end < stop && cells.first().is_some_and(|c| c.row == end) {
                    let n = cells.partition_point(|c| c.row == end);
                    let (candidate, rest) = cells.split_at(n);
                    if candidate.len() != this_row.len()
                        || !candidate.iter().zip(this_row).all(|(a, b)| {
                            a.column == b.column
                                && a.xf == b.xf
                                && a.value == Value::Blank
                                && a.formula.is_none()
                        })
                    {
                        break;
                    }
                    cells = rest;
                    end += 1;
                }
            }
            Some(end)
        };
        let Some(next) = next else {
            return Ok(false);
        };
        out.clear();
        out.push_str("<table:table-row");
        repeat_attr(out, "rows", next - row);
        let info = sheet.rows.get(&row).copied().unwrap_or_default();
        let height = info.height.or(sheet.default_row_height);
        if let Some(height) = height.filter(|h| *h != 0) {
            let _ = write!(out, r#" table:style-name="ro{height}""#);
        }
        if info.hidden || height == Some(0) {
            out.push_str(r#" table:visibility="collapse""#);
        }
        if let Some(xf) = info.xf {
            default_style(out, model.styles, xf);
        }
        out.push('>');
        row_cells(out, model, row, this_row, &active, column_defaults, rec)?;
        out.push_str("</table:table-row>");
        row = next;
        Ok(true)
    }
}

fn default_style(out: &mut String, styles: &Styles, xf: u32) {
    let name = styles.cell(xf).0;
    if !name.is_empty() {
        let _ = write!(out, r#" table:default-cell-style-name="{name}""#);
    }
}

fn repeat_attr(out: &mut String, axis: &str, repeat: u32) {
    if repeat > 1 {
        let _ = write!(out, r#" table:number-{axis}-repeated="{repeat}""#);
    }
}

/// Column declarations in document order, including gaps. Their default
/// cell styles are also used to decide which direct overrides to emit.
pub(super) struct ColumnSpan {
    end: u32,
    width: Option<f64>,
    hidden: bool,
    xf: u32,
}

pub(super) fn columns(sheet: &Sheet) -> Vec<ColumnSpan> {
    let default = |end| ColumnSpan {
        end,
        width: sheet.default_column_width,
        hidden: false,
        xf: 0,
    };
    let mut declared: Vec<_> = sheet.columns.iter().collect();
    declared.sort_by_key(|c| c.first);
    let mut spans = Vec::new();
    let mut pos = 0;
    for c in declared {
        if c.first > pos {
            spans.push(default(c.first));
            pos = c.first;
        }
        if pos <= c.last {
            pos = c.last + 1;
            spans.push(ColumnSpan {
                end: pos,
                width: c.width.or(sheet.default_column_width),
                hidden: c.hidden,
                xf: c.xf.unwrap_or(0),
            });
        }
    }
    let extent = if sheet.default_column_width.is_some() {
        litchi_sheet::COLUMNS
    } else {
        sheet
            .cells
            .iter()
            .map(|c| c.column)
            .chain(sheet.merges.iter().map(|r| r.last_column))
            .max()
            .unwrap_or(0)
            + 1
    };
    if extent > pos {
        spans.push(default(extent));
    }
    spans
}

fn empty(out: &mut String, covered: bool, repeat: u32) {
    if repeat == 0 {
        return;
    }
    out.push_str(if covered {
        "<table:covered-table-cell"
    } else {
        "<table:table-cell"
    });
    repeat_attr(out, "columns", repeat);
    out.push_str("/>");
}

fn row_cells(
    out: &mut String,
    model: &Cells<'_>,
    row: u32,
    mut cells: &[Cell],
    active: &BTreeMap<u32, Range>,
    column_defaults: &[ColumnSpan],
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut columns = column_defaults.iter().peekable();
    let mut merges = active.values().peekable();
    let mut col = 0;
    loop {
        while merges.next_if(|r| r.last_column < col).is_some() {}
        let range = merges.peek().copied();
        let next_cell = cells.first().map(|c| c.column);
        let next_merge = range.map(|r| r.first_column.max(col));
        let Some(next) = next_cell.into_iter().chain(next_merge).min() else {
            break;
        };
        empty(out, false, next - col);
        col = next;
        let inside = range.filter(|r| r.first_column <= col);
        let anchor = inside.filter(|r| r.first_row == row && r.first_column == col);
        let covered = inside.is_some() && anchor.is_none();
        if let Some(cell) = cells.first().filter(|c| c.column == col) {
            let end = if let Some(r) = inside {
                if anchor.is_some() {
                    col + 1
                } else {
                    r.last_column + 1
                }
            } else {
                range.map_or(u32::MAX, |r| r.first_column)
            };
            let mut run = 1;
            if cell.formula.is_none() {
                for c in &cells[1..] {
                    if c.column >= end
                        || c.column != col + run
                        || c.xf != cell.xf
                        || c.formula.is_some()
                        || !model.equal_values(&cell.value, &c.value)
                    {
                        break;
                    }
                    run += 1;
                }
            }
            while columns.next_if(|c| c.end <= col).is_some() {}
            // The same column default must cover the entire repeated cell.
            let column_default = columns.peek().filter(|c| col + run <= c.end).map(|c| c.xf);
            let layout = CellRun {
                covered,
                span: anchor.copied(),
                repeat: run,
                column_default,
            };
            model.write(out, cell, layout, rec)?;
            cells = &cells[run as usize..];
            col += run;
        } else if let Some(r) = anchor {
            out.push_str("<table:table-cell");
            span_attrs(out, *r, false);
            out.push_str("/>");
            col += 1;
        } else if let Some(r) = inside {
            let end = next_cell.unwrap_or(u32::MAX).min(r.last_column + 1);
            empty(out, true, end - col);
            col = end;
        }
    }
    if col == 0 {
        empty(out, false, 1);
    }
    Ok(())
}

/// The worksheet facade admits only blank covered cells. If a source keeps
/// independent values inside a merge, preserve them and report the merge.
fn covered_value(cells: &[Cell], r: &Range) -> bool {
    let mut i = cells.partition_point(|c| (c.row, c.column) <= (r.first_row, r.first_column));
    while let Some(c) = cells.get(i) {
        if c.row > r.last_row {
            break;
        }
        if c.column < r.first_column {
            i += cells[i..].partition_point(|v| v.row == c.row && v.column < r.first_column);
        } else if c.column > r.last_column {
            i += cells[i..].partition_point(|v| v.row == c.row);
        } else {
            if c.value != Value::Blank || c.formula.is_some() {
                return true;
            }
            i += 1;
        }
    }
    false
}
