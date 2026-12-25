//! Sweep the stored cells and merge boundaries in row order. Empty bands
//! and covered rectangles take one XML run regardless of their area.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use super::{
    cells::{CellRun, Cells, span_attrs},
    names,
    styles::{Styles, width_twips},
};
use crate::shared::odf::xml::escaped;
use crate::sheet::model::*;
use crate::{Category, Location, Reason, Result, report::Recorder};

pub(super) fn write_table(
    model: Cells<'_>,
    sheet: &Sheet,
    rec: &mut Recorder<'_>,
    mut send: impl FnMut(&str) -> Result<()>,
) -> Result<()> {
    let columns = columns(sheet, model.styles, model.runs);
    let mut out = opening(&model, sheet, &columns);
    send(&out)?;
    let mut next = rows(&model, sheet, &columns);
    while next(&mut out, rec)? {
        send(&out)?;
    }
    out.clear();
    names::write_names(&mut out, model.book, NameScope::Sheet(model.sheet), rec)?;
    out.push_str("</table:table>");
    send(&out)
}

pub(super) fn opening(model: &Cells<'_>, sheet: &Sheet, columns: &Columns) -> String {
    let mut out = format!(r#"<table:table table:name="{}""#, escaped(&sheet.name));
    if sheet.visibility != Visibility::Visible {
        out.push_str(r#" table:style-name="hidden""#);
    }
    if let Some(ranges) = names::print_ranges(model.book, model.sheet) {
        let _ = write!(out, r#" table:print-ranges="{}""#, escaped(&ranges));
    }
    out.push('>');
    let mut first = 0;
    for col in &columns.spans {
        out.push_str("<table:table-column");
        repeat_attr(&mut out, "columns", col.end - first);
        if let Some(width) = col.width.filter(|w| width_twips(*w) != 0) {
            let _ = write!(out, r#" table:style-name="co{}""#, width_twips(width));
        }
        if col.hidden || col.width == Some(0.) {
            out.push_str(r#" table:visibility="collapse""#);
        }
        default_style(&mut out, model.styles.cell(col.xf).0);
        out.push_str("/>");
        first = col.end;
    }
    out
}

/// Each invocation writes a single physical row, including its repeat count.
pub(super) fn rows<'a>(
    model: &'a Cells<'a>,
    sheet: &'a Sheet,
    columns: &'a Columns,
) -> impl FnMut(&mut String, &mut Recorder<'_>) -> Result<bool> + 'a {
    // Calc can apply a row's default cell style to unstyled cells in the
    // preceding row. Use column inheritance only on sheets without row defaults.
    let styled_rows = sheet.rows.values().filter(|info| info.xf.is_some()).count();
    let column_defaults = if styled_rows == 0 {
        columns.spans.as_slice()
    } else {
        &[]
    };
    let column_end = columns.styled_end;
    let mut reported_partial_row = false;
    let mut starts = sheet.merges.clone();
    starts.sort_unstable();
    // Calc applies column defaults only where a row contains cell elements.
    // An unstyled empty row and cell can repeat to both grid boundaries.
    let mut bounds = BTreeSet::from([if column_end == 0 {
        1
    } else {
        litchi_sheet::ROWS
    }]);
    for r in &starts {
        bounds.extend([
            r.first_row,
            r.first_row.saturating_add(1),
            r.last_row.saturating_add(1),
        ]);
    }
    let mut previous = None;
    let mut preceding_rows = BTreeSet::new();
    for (&row, &info) in &sheet.rows {
        if column_end != 0
            && info.xf.is_some()
            && let Some(before) = row.checked_sub(1)
            && sheet.rows.get(&before).is_none_or(|info| info.xf.is_none())
        {
            // A repeated blank band must not acquire the next row's format.
            // Isolate its last row and give its blanks their own column styles.
            bounds.insert(before);
            preceding_rows.insert(before);
        }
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
    let row_style_width = row_style_width(sheet, styled_rows + preceding_rows.len(), model.runs);
    let mut runs = model.runs;
    let mut expanded = Vec::new();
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
        let start = sheet.cells.len() - cells.len();
        let (this_runs, remaining) =
            runs.split_at(runs.partition_point(|(i, _)| *i < start + count));
        runs = remaining;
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
            let plain =
                |c: &Cell| c.value == Value::Blank && c.formula.is_none() && !model.notes.at(c);
            if this_row.iter().all(plain) {
                // Identically styled stored blanks are also row runs. Stop at
                // changes to the row properties or the active merged ranges.
                let stop = bounds.peek().copied().unwrap_or(u32::MAX);
                while end < stop && cells.first().is_some_and(|c| c.row == end) {
                    let n = cells.partition_point(|c| c.row == end);
                    let (candidate, rest) = cells.split_at(n);
                    let offset = sheet.cells.len() - cells.len();
                    let (candidate_runs, remaining) =
                        runs.split_at(runs.partition_point(|(i, _)| *i < offset + n));
                    if !candidate.iter().all(plain)
                        || !blank_columns(candidate, candidate_runs, offset)
                            .eq(blank_columns(this_row, this_runs, start))
                    {
                        break;
                    }
                    runs = remaining;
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
        out.push_str("<table-row");
        repeat_attr(out, "rows", next - row);
        let info = sheet.rows.get(&row).copied().unwrap_or_default();
        let height = info.height.or(sheet.default_row_height);
        if let Some(height) = height.filter(|h| *h != 0) {
            let _ = write!(out, r#" table:style-name="ro{height}""#);
        }
        if info.hidden || height == Some(0) {
            if height.is_none_or(|h| h == 0) {
                out.push_str(r#" table:style-name="ro0""#);
            }
            out.push_str(r#" table:visibility="collapse""#);
        }
        let defaults = CellDefaults {
            row: info.xf.map_or("", |xf| model.styles.cell(xf).0),
            columns: column_defaults,
            width: row_style_width,
            explicit_columns: if preceding_rows.contains(&row) {
                &columns.spans
            } else {
                &[]
            },
            column_end: if info.xf.is_none() && next == litchi_sheet::ROWS && column_end != 0 {
                litchi_sheet::COLUMNS
            } else {
                column_end
            },
        };
        default_style(out, defaults.row);
        out.push('>');
        // Expand at most one physical row. The existing merge sweep can then
        // split runs at anchors, covered cells and column style changes.
        let this_row = if this_runs.is_empty() {
            this_row
        } else {
            expanded.clear();
            let mut ends = this_runs.iter().peekable();
            for (i, cell) in this_row.iter().enumerate() {
                expanded.push(cell.clone());
                if let Some(&(_, last)) = ends.next_if(|(at, _)| *at == start + i) {
                    expanded.extend((cell.column + 1..=last).map(|column| Cell {
                        column,
                        ..cell.clone()
                    }));
                }
            }
            &expanded
        };
        if row_cells(out, model, row, this_row, &active, defaults, rec)? && !reported_partial_row {
            rec.degraded(
                Category::CellStyles,
                Location::Sheet { sheet: model.sheet },
                Reason::Approximated,
            )?;
            reported_partial_row = true;
        }
        out.push_str("</table-row>");
        row = next;
        Ok(true)
    }
}

fn blank_columns<'a>(
    row: &'a [Cell],
    runs: &'a [(usize, u32)],
    start: usize,
) -> impl Iterator<Item = (u32, u32)> + 'a {
    let mut ends = runs.iter().peekable();
    row.iter().enumerate().flat_map(move |(i, cell)| {
        let last = ends
            .next_if(|(at, _)| *at == start + i)
            .map_or(cell.column, |&(_, last)| last);
        (cell.column..=last).map(move |column| (column, cell.xf))
    })
}

fn default_style(out: &mut String, name: &str) {
    if !name.is_empty() {
        let _ = write!(out, r#" table:default-cell-style-name="{name}""#);
    }
}

fn repeat_attr(out: &mut String, axis: &str, repeat: u32) {
    if repeat > 1 {
        let _ = write!(out, r#" t:number-{axis}-repeated="{repeat}""#);
    }
}

/// Column declarations in document order and the end of the last non-default format.
pub(super) struct Columns {
    spans: Vec<ColumnSpan>,
    styled_end: u32,
}

struct ColumnSpan {
    end: u32,
    width: Option<f64>,
    hidden: bool,
    xf: u32,
}

pub(super) fn columns(sheet: &Sheet, styles: &Styles, runs: &[(usize, u32)]) -> Columns {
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
    let plain = styles.cell(0).0;
    let styled_end = spans
        .iter()
        .rfind(|col| {
            let style = styles.cell(col.xf).0;
            !style.is_empty() && style != plain
        })
        .map_or(0, |col| col.end);
    // The final repeated row covers the full grid. End the formatted columns
    // explicitly so Calc does not extend the last one's style across that row.
    let extent = if styled_end != 0
        || sheet.default_column_width.is_some()
        || sheet.rows.values().any(|info| info.xf.is_some())
    {
        litchi_sheet::COLUMNS
    } else {
        stored_columns(sheet, runs)
    };
    if extent > pos {
        spans.push(default(extent));
    }
    Columns { spans, styled_end }
}

fn stored_columns(sheet: &Sheet, runs: &[(usize, u32)]) -> u32 {
    sheet
        .cells
        .iter()
        .map(|c| c.column)
        .chain(sheet.merges.iter().map(|r| r.last_column))
        .chain(runs.iter().map(|&(_, last)| last))
        .max()
        .unwrap_or(0)
        .saturating_add(1)
}

/// The ODS reader charges styled blank repeats as logical cells. Reserve
/// stored cells, merge spans and their covered cells before extending rows.
fn row_style_width(sheet: &Sheet, styled_rows: usize, runs: &[(usize, u32)]) -> u32 {
    if styled_rows == 0 {
        return 0;
    }
    let limit = litchi_ods::StreamingLimits::default().max_cells() as u64;
    let mut remaining = limit.saturating_sub(sheet.cells.len() as u64);
    for &(index, last) in runs {
        remaining = remaining.saturating_sub(u64::from(last - sheet.cells[index].column));
    }
    for range in &sheet.merges {
        let rows = u64::from(range.last_row.saturating_sub(range.first_row)) + 1;
        let cols = u64::from(range.last_column.saturating_sub(range.first_column)) + 1;
        remaining = remaining.saturating_sub(rows.saturating_mul(cols).saturating_mul(2));
    }
    let width = (remaining / styled_rows as u64).min(u64::from(litchi_sheet::COLUMNS)) as u32;
    if width < litchi_sheet::COLUMNS && width < stored_columns(sheet, runs) {
        // Some rows can already exceed this share. Keep their original extents.
        return 0;
    }
    width
}

struct CellDefaults<'a> {
    row: &'a str,
    columns: &'a [ColumnSpan],
    width: u32,
    explicit_columns: &'a [ColumnSpan],
    column_end: u32,
}

impl CellDefaults<'_> {
    fn column_styles_from(&self, col: u32) -> &[ColumnSpan] {
        let start = self
            .explicit_columns
            .partition_point(|span| span.end <= col);
        &self.explicit_columns[start..]
    }

    /// Write a gap in column-style runs on the row immediately before a row
    /// default. An unstyled remainder uses no logical-cell budget on reopen.
    fn gap(
        &self,
        out: &mut String,
        styles: &Styles,
        covered: bool,
        mut col: u32,
        end: u32,
    ) -> bool {
        let explicit_end = if covered { end } else { end.min(self.width) };
        if col < explicit_end && !self.explicit_columns.is_empty() {
            for span in self.column_styles_from(col) {
                let next = span.end.min(explicit_end);
                empty(out, covered, next - col, styles.cell(span.xf).0);
                col = next;
                if col == explicit_end {
                    break;
                }
            }
        }
        empty(out, covered, end - col, self.row);
        col < end && !self.explicit_columns.is_empty()
    }
}

fn cell_style(out: &mut String, name: &str) {
    if !name.is_empty() {
        let _ = write!(out, r#" t:style-name="{name}""#);
    }
}

fn empty(out: &mut String, covered: bool, repeat: u32, style: &str) {
    if repeat == 0 {
        return;
    }
    out.push_str(if covered {
        "<covered-table-cell"
    } else {
        "<table-cell"
    });
    cell_style(out, style);
    repeat_attr(out, "columns", repeat);
    out.push_str("/>");
}

fn row_cells(
    out: &mut String,
    model: &Cells<'_>,
    row: u32,
    mut cells: &[Cell],
    active: &BTreeMap<u32, Range>,
    defaults: CellDefaults<'_>,
    rec: &mut Recorder<'_>,
) -> Result<bool> {
    let mut columns = defaults.columns.iter().peekable();
    let mut merges = active.values().peekable();
    let mut col = 0;
    let mut partial = false;
    loop {
        while merges.next_if(|r| r.last_column < col).is_some() {}
        let range = merges.peek().copied();
        let next_cell = cells.first().map(|c| c.column);
        let next_merge = range.map(|r| r.first_column.max(col));
        let Some(next) = next_cell.into_iter().chain(next_merge).min() else {
            break;
        };
        partial |= defaults.gap(out, model.styles, false, col, next);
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
            if cell.formula.is_none()
                && model.prepared_formula(cell).is_none()
                && !model.notes.at(cell)
            {
                for c in &cells[1..] {
                    if c.column >= end
                        || c.column != col + run
                        || c.xf != cell.xf
                        || c.formula.is_some()
                        || model.prepared_formula(c).is_some()
                        || model.notes.at(c)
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
            let start = out.len();
            model.write(out, cell, layout, rec)?;
            model.notes.write(out, start, cell, covered);
            cells = &cells[run as usize..];
            col += run;
        } else if let Some(r) = anchor {
            out.push_str("<table-cell");
            let style = if let Some(span) = defaults.column_styles_from(col).first() {
                model.styles.cell(span.xf).0
            } else {
                defaults.row
            };
            cell_style(out, style);
            span_attrs(out, *r, false);
            out.push_str("/>");
            col += 1;
        } else if let Some(r) = inside {
            let end = next_cell.unwrap_or(u32::MAX).min(r.last_column + 1);
            partial |= defaults.gap(out, model.styles, true, col, end);
            col = end;
        }
    }
    let end = if defaults.row.is_empty() {
        defaults.column_end
    } else {
        // A plain row only needs to override columns with a different format.
        let required = if defaults.row == model.styles.cell(0).0 {
            defaults.column_end
        } else {
            litchi_sheet::COLUMNS
        };
        partial |= col.max(defaults.width) < required;
        defaults.width
    };
    partial |= defaults.gap(out, model.styles, false, col, end.max(col).max(1));
    Ok(partial)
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
