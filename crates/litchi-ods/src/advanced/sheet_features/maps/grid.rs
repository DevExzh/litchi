//! Intersect physical row and cell runs with rule boundaries. Missing runs
//! are represented by a single empty tail. Excel needs direct maps even on empty cells.

use super::super::{
    RowRun, column_runs,
    layout::{compact, shift::Grid},
    set_attr,
};
use super::{Result, Rules, Splice, after_rows, attribute, cell_runs, row_runs, styles::Styles};

const ROWS: &str = "table:number-rows-repeated";
const COLS: &str = "table:number-columns-repeated";
const DEFAULT: &[u8] = b"table:default-cell-style-name";

fn repeated(tag: &str, key: &str, n: u32) -> Result<String> {
    set_attr(tag, key, (n > 1).then(|| n.to_string()).as_deref())
}

// Projection can extend a sheet but must never erase producer markup.
// A local namespace declaration identifies runs we created. Only their
// repeat counts and plain conditional styles are expendable.
fn padding(grid: &Grid<'_>, run: &RowRun, styles: &mut Styles, row: bool) -> Result<bool> {
    let Grid {
        xml, spans, table, ..
    } = *grid;
    let s = &spans[run.span];
    let tag = &xml[s.start..s.tag_end];
    if !tag.contains("xmlns:cfpad=") {
        return Ok(false);
    }
    if !row {
        if s.local != "table-cell" || !tag.ends_with("/>") {
            return Ok(false);
        }
        let mut bare = repeated(tag, COLS, 1)?;
        if let Some(name) = attribute(xml, s, b"table:style-name")? {
            if !styles.padding_map(&name) {
                return Ok(false);
            }
            bare = set_attr(&bare, "table:style-name", None)?;
        }
        return Ok(bare == blank_cell());
    }
    if s.parent != Some(table) || repeated(tag, ROWS, 1)? != blank_row() {
        return Ok(false);
    }
    let mut cursor = s.tag_end;
    for cell in cell_runs(xml, spans, run.span)? {
        if spans[cell.span].start != cursor || !padding(grid, &cell, styles, false)? {
            return Ok(false);
        }
        cursor = spans[cell.span].end;
    }
    Ok(cursor == s.close_start)
}

#[inline(never)]
fn blank_cell() -> String {
    r#"<table:table-cell xmlns:cfpad="urn:litchi:ods:padding"/>"#.to_owned()
}
#[inline(never)]
fn blank_row() -> String {
    r#"<table:table-row xmlns:cfpad="urn:litchi:ods:padding">"#.to_owned()
}

// Structural insertion needs space only when a generated tail reaches
// the grid edge. Leave the rest in place for ordinary address shifting.
pub(super) fn make_space(grid: &Grid<'_>, insert: super::Insert) -> Result<Vec<Splice>> {
    let Grid {
        xml, spans, table, ..
    } = *grid;
    let mut styles = Styles::read(xml, spans, &Default::default())?;
    let mut edits = Vec::new();
    let rows = row_runs(xml, spans, table)?;
    let mut shorten = |runs: &[RowRun], rows: bool, count: u32| -> Result<()> {
        let limit = if rows {
            super::super::MAX_ROWS
        } else {
            super::super::MAX_COLUMNS
        };
        let Some(last) = runs.last() else {
            return Ok(());
        };
        let mut n = last
            .first
            .saturating_add(last.repeat)
            .saturating_add(count)
            .saturating_sub(limit);
        for r in runs.iter().rev() {
            if n == 0 || !padding(grid, r, &mut styles, rows)? {
                break;
            }
            let s = &spans[r.span];
            let rest = r.repeat.saturating_sub(n);
            let bytes = if rest == 0 {
                Vec::new()
            } else {
                grid.fragment(r, rest, if rows { ROWS } else { COLS }, &[], true)?
                    .into_bytes()
            };
            edits.push((s.start..s.end, bytes));
            n = n.saturating_sub(r.repeat);
        }
        Ok(())
    };
    match insert {
        super::Insert::Rows(n) => shorten(&rows, true, n)?,
        super::Insert::Column => {
            for row in rows {
                shorten(&cell_runs(xml, spans, row.span)?, false, 1)?
            }
        },
    }
    Ok(edits)
}

fn cuts(runs: &[RowRun], boundaries: &mut Vec<u32>) {
    boundaries.push(0);
    boundaries.extend(runs.iter().map(|r| r.first.saturating_add(r.repeat)));
    boundaries.sort_unstable();
    boundaries.dedup();
}

#[inline(never)]
fn covering(rules: &Rules, active: &[(u32, u32, usize, usize)], col: u32) -> String {
    let mut maps = String::new();
    let mut prev = None;
    for &(lo, hi, i, _) in active {
        if lo <= col && col <= hi && prev != Some(i) {
            maps.push_str(&rules.maps[i]);
            prev = Some(i);
        }
    }
    maps
}

// Account for the union, charging each newly styled run to its first
// applicable rule. Keep a row of headroom for subsequent ordinary edits.
#[cold]
pub(super) fn project(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Vec<Splice>,
    reconcile: bool,
) -> Result<usize> {
    use crate::worksheet::validation::{MAX_LOGICAL_CELLS, MAX_PHYSICAL_RUNS};
    let xml = grid.xml;
    let mut cutoff = rules.maps.len();
    let limit = MAX_LOGICAL_CELLS as u64 - u64::from(super::super::MAX_COLUMNS);
    let mut upper = grid.spans.len() as u64;
    if grid.spans.len() >= MAX_PHYSICAL_RUNS / 2
        && row_runs(xml, grid.spans, grid.table)?
            .len()
            .saturating_add(rules.ranges.len().saturating_mul(2))
            > MAX_PHYSICAL_RUNS
    {
        cutoff = 0;
    }
    for &((a, b, c, d), _) in &rules.ranges {
        upper = upper.saturating_add(u64::from(c - a + 1) * u64::from(d - b + 1));
    }
    let mode = || {
        if reconcile {
            Mode::Reconcile
        } else {
            Mode::Write
        }
    };
    if cutoff > 0 && (upper >= limit || xml.contains("-spanned=") || xml.contains("-repeated=")) {
        let mut costs = vec![0; rules.maps.len() + 1];
        walk(
            grid,
            rules,
            styles,
            &mut Vec::new(),
            mode(),
            &mut costs,
            cutoff,
        )?;
        let mut total = costs[0];
        for (i, &charge) in costs[1..].iter().enumerate() {
            total = total.saturating_add(charge);
            if total > limit && charge != 0 {
                cutoff = i;
                break;
            }
        }
    }
    walk(grid, rules, styles, edits, mode(), &mut [], cutoff)?;
    Ok(cutoff)
}

enum Mode<'a> {
    Write,
    Reconcile,
    Check,
    Coverage(&'a mut [bool]),
}

// Consume occurrences in the order of the old catalog on each physical
// run. One map cannot belong both to a surviving comparison and to an
// identical, overlapping comparison which Calc alone displays.
pub(super) fn coverage(grid: &Grid<'_>, rules: &Rules, styles: &mut Styles) -> Result<Vec<bool>> {
    let mut covered = vec![false; rules.ranges.len()];
    walk(
        grid,
        rules,
        styles,
        &mut Vec::new(),
        Mode::Coverage(&mut covered),
        &mut [],
        rules.maps.len(),
    )?;
    Ok(covered)
}

pub(super) fn check(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    cutoff: usize,
) -> Result<()> {
    walk(
        grid,
        rules,
        styles,
        &mut Vec::new(),
        Mode::Check,
        &mut [],
        cutoff,
    )
}

#[cold]
fn walk(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Vec<Splice>,
    mut mode: Mode<'_>,
    costs: &mut [u64],
    cutoff: usize,
) -> Result<()> {
    let measure = !costs.is_empty();
    let inspect = matches!(mode, Mode::Check | Mode::Coverage(_));
    let Grid {
        xml, spans, table, ..
    } = *grid;
    let mut rows = row_runs(xml, spans, table)?;
    while matches!(mode, Mode::Write)
        && let Some(last) = rows.last()
        && padding(grid, last, styles, true)?
    {
        let s = &spans[last.span];
        if !measure {
            edits.push((s.start..s.end, Vec::new()));
        }
        rows.pop();
    }
    let mut breaks = Vec::new();
    // Update the priority-ordered active list only at range edges.
    let mut events = Vec::with_capacity(2 * rules.ranges.len());
    for (i, &((top, _, bottom, _), rule)) in rules.ranges.iter().enumerate() {
        if rule >= cutoff {
            break;
        }
        breaks.extend([top, bottom + 1]);
        events.extend([(top, i), (bottom + 1, i)]);
    }
    events.sort_unstable();
    let mut event = 0;
    let mut active = Vec::new();
    cuts(&rows, &mut breaks);
    let mut defaults: Vec<(u32, u32, String)> = Vec::new();
    for c in column_runs(xml, spans, table)? {
        let span = &spans[c.span];
        if let Some(name) = attribute(xml, span, DEFAULT)? {
            if !measure && !inspect && styles.mapped(&name) {
                let mut tag = styles.default_tag(&xml[span.start..span.tag_end], &name)?;
                tag.push_str(&xml[span.tag_end..span.end]);
                edits.push((span.start..span.end, compact(tag)?));
            }
            defaults.push((c.first, c.first.saturating_add(c.repeat), name));
        }
    }
    let mut extra = String::new();
    let mut replacement = String::new();
    let mut idx = 0;
    for part in breaks.windows(2) {
        let (first, end) = (part[0], part[1]);
        let run = rows.get(idx);
        let row = run.map(|r| &spans[r.span]);
        let mut cells = match run {
            Some(r) => cell_runs(xml, spans, r.span)?,
            None => Vec::new(),
        };
        let mut trimmed = None;
        while matches!(mode, Mode::Write)
            && let Some(last) = cells.last()
            && padding(grid, last, styles, false)?
        {
            let s = &spans[last.span];
            let (start, finish) = trimmed.unwrap_or((s.end, s.end));
            if s.end != start {
                break;
            }
            trimmed = Some((s.start, finish));
            cells.pop();
        }
        let mut boundaries = Vec::new();
        while let Some(&(at, idx)) = events.get(event)
            && at == first
        {
            let ((top, left, _, right), rule) = rules.ranges[idx];
            let interval = (left, right, rule, idx);
            let k = active.partition_point(|&(_, _, _, i)| i < idx);
            if top == first {
                active.insert(k, interval);
            } else {
                active.remove(k);
            }
            event += 1;
        }
        for &(left, right, ..) in &active {
            boundaries.extend([left, right + 1]);
        }
        cuts(&cells, &mut boundaries);
        let last = boundaries.last().copied().unwrap_or_default();
        let parent = row
            .map(|r| attribute(xml, r, DEFAULT))
            .transpose()?
            .flatten();
        if parent.is_none() {
            for &(lo, hi, ref name) in &defaults {
                if styles.mapped(name)
                    || active
                        .iter()
                        .any(|&(left, right, ..)| lo <= right && left < hi)
                {
                    boundaries.extend([lo.min(last), hi.min(last)]);
                }
            }
            boundaries.sort_unstable();
            boundaries.dedup();
        }
        let mut body = String::new();
        let mut cursor = row.map_or(0, |r| r.tag_end);
        let mut ci = 0;
        for part in boundaries.windows(2) {
            let (col, next) = (part[0], part[1]);

            let cell = cells.get(ci);
            let s = cell.map(|r| &spans[r.span]);
            let default = parent
                .as_deref()
                .or_else(|| {
                    defaults
                        .get(defaults.partition_point(|c| c.1 <= col))
                        .filter(|c| c.0 <= col)
                        .map(|x| x.2.as_str())
                })
                .unwrap_or("");
            let key = "table:style-name";
            let current = s
                .map(|s| attribute(xml, s, key.as_bytes()))
                .transpose()?
                .flatten()
                .unwrap_or_default();
            if measure {
                let mut count = u64::from(next - col) * u64::from(end - first);
                let occupied = if let Some(s) = s {
                    let tag = &xml[s.start..s.tag_end];
                    if tag.contains("-spanned=") {
                        for key in [
                            b"table:number-columns-spanned".as_slice(),
                            b"table:number-rows-spanned",
                        ] {
                            if let Some(value) = attribute(xml, s, key)? {
                                let span = value.trim().parse::<u32>().map_err(|_| {
                                    super::super::invalid_error("invalid ODS merge span")
                                })?;
                                count = count.saturating_mul(u64::from(span));
                            }
                        }
                    }
                    parent.is_some()
                        || !current.is_empty()
                        || s.local != "table-cell"
                        || !tag.ends_with("/>")
                        || tag.contains("office:")
                        || tag.contains("formula")
                        || tag.contains("-spanned=")
                } else {
                    false
                };
                let slot = if occupied {
                    Some(0)
                } else {
                    active
                        .iter()
                        .find(|&&(a, b, ..)| a <= col && col <= b)
                        .map(|&(_, _, i, _)| i + 1)
                        .or_else(|| parent.as_ref().map(|_| 0))
                };
                if let Some(i) = slot {
                    costs[i] = costs[i].saturating_add(count);
                }
                if cell.is_some_and(|c| c.first.saturating_add(c.repeat) == next) {
                    ci += 1;
                }
                continue;
            }
            let mut maps = String::new();
            if let Mode::Coverage(covered) = &mut mode {
                let mut remaining = styles.actual(&current, default);
                let mut prev = None;
                for &(lo, hi, i, area) in &active {
                    if remaining.is_empty() {
                        break;
                    }
                    if lo <= col && col <= hi && prev != Some(i) {
                        if let Some((_, rest)) = remaining.split_once(rules.maps[i].as_str()) {
                            covered[area] = true;
                            remaining = rest;
                        }
                        prev = Some(i);
                    }
                }
            } else {
                maps = covering(rules, &active, col);
                styles.check(&current, default, &maps);
            }
            if inspect {
                if matches!(mode, Mode::Check)
                    && (styles.inconsistent || (cell.is_none() && !maps.is_empty()))
                {
                    return super::super::invalid(format!(
                        "ODS conditional maps at {}.{}{} do not match the requested rules",
                        grid.sheet,
                        super::super::column_letters(col),
                        first + 1
                    ));
                }
                if cell.is_some_and(|c| c.first.saturating_add(c.repeat) == next) {
                    ci += 1;
                }
                continue;
            }
            let name = styles.select(&current, default, &maps)?;
            let mut tag = s.map_or_else(blank_cell, |s| xml[s.start..s.tag_end].to_owned());
            if let Some(s) = s
                && cursor < s.start
            {
                body.push_str(&xml[cursor..s.start]);
            }
            if current != name {
                tag = set_attr(&tag, key, (!name.is_empty()).then_some(&name))?;
            }
            if cell.is_none() && next - col != 1 {
                tag = repeated(&tag, COLS, next - col)?;
            }
            if let (Some(s), Some(cell)) = (s, cell) {
                let original = col == cell.first && run.is_some_and(|r| first == r.first);
                if original && next - col == cell.repeat {
                    body.push_str(&tag);
                    body.push_str(&xml[s.tag_end..s.end]);
                } else {
                    body.push_str(&grid.fragment(
                        cell,
                        next - col,
                        COLS,
                        &[(s.start..s.tag_end, tag.into_bytes())],
                        original,
                    )?);
                }
                cursor = s.end;
                if cell.first.saturating_add(cell.repeat) == next {
                    ci += 1;
                }
            } else {
                body.push_str(&tag);
            }
        }
        if measure || inspect {
            if run.is_some_and(|r| end == r.first.saturating_add(r.repeat)) {
                idx += 1;
            }
            continue;
        }
        if let (Some(s), Some(run)) = (row, run) {
            if let Some((a, b)) = trimmed {
                body.push_str(&xml[cursor..a]);
                cursor = b;
            }
            if cursor < s.close_start {
                body.push_str(&xml[cursor..s.close_start]);
            }
            let tag = &xml[s.start..s.tag_end];
            let count = end - first;
            let ordinary = styles.default_tag(tag, parent.as_deref().unwrap_or(""))?;
            if ordinary == tag
                && count == run.repeat
                && body == xml[s.tag_end..s.close_start.max(s.tag_end)]
            {
                idx += 1;
                continue;
            }
            let mut tag = ordinary;
            if tag.ends_with("/>") {
                tag.truncate(tag.len() - 2);
                tag.push('>');
                if count != run.repeat {
                    tag = repeated(&tag, ROWS, count)?;
                }
                replacement.push_str(&tag);
                replacement.push_str(&body);
                replacement.push_str("</table:table-row>");
            } else {
                let parts = [
                    (s.start..s.tag_end, tag.into_bytes()),
                    (s.tag_end..s.close_start, body.into_bytes()),
                ];
                // The individual cell fragments already omitted every later anchor.
                replacement.push_str(&grid.fragment(run, count, ROWS, &parts, true)?);
            }
            if end == run.first.saturating_add(run.repeat) {
                edits.push((s.start..s.end, compact(std::mem::take(&mut replacement))?));
                idx += 1;
            }
        } else {
            let tag = repeated(&blank_row(), ROWS, end - first)?;
            extra.push_str(&tag);
            if body.is_empty() {
                body = blank_cell();
            }
            extra.push_str(&body);
            extra.push_str("</table:table-row>");
        }
    }
    if !extra.is_empty() {
        let at = after_rows(spans, table);
        edits.push((at..at, extra.into_bytes()));
    }
    Ok(())
}
