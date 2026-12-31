//! Intersect physical row and cell runs with rule boundaries. Missing runs
//! are represented by a single empty tail. Excel needs direct maps even on empty cells.

use super::super::{RowRun, column_runs, layout::shift::Grid, set_attr};
use super::{
    Change, Fragment, Plan, Result, Rules, Splice, after_rows, attribute, cell_runs, row_runs,
    splice, styles::Styles,
};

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
    if !tag.contains("xmlns:cfpad") {
        return Ok(false);
    }
    let (_, attrs, empty) = super::super::tag_parts(tag)?;
    let mut marked = false;
    for (key, value) in attrs {
        match key.as_str() {
            "xmlns:cfpad" => marked = value == "urn:litchi:ods:padding",
            ROWS if row => {},
            COLS if !row => {},
            "table:style-name" if !row && styles.padding_map(&value) => {},
            _ => return Ok(false),
        }
    }
    if !row {
        return Ok(marked && empty && s.local == "table-cell");
    }
    if !marked || empty || s.parent != Some(table) {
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
fn covering(
    rules: &Rules,
    active: &[(u32, u32, usize, usize)],
    col: u32,
    maps: &mut super::Assignment,
) {
    maps.keys.clear();
    maps.origins.clear();
    let mut prev = None;
    for &(lo, hi, i, _) in active {
        if lo <= col && col <= hi && prev != Some(i) {
            maps.keys.push_str(&rules.maps[i]);
            if let Some(&origin) = rules.origins.get(i) {
                maps.origins.push(origin);
            }
            prev = Some(i);
        }
    }
}

// Account for the union, charging each newly styled run to its first
// applicable rule. Keep a row of headroom for subsequent ordinary edits.
#[cold]
pub(super) fn project(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Plan,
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
    if cutoff > 0 && (upper >= limit || xml.contains("-spanned") || xml.contains("-repeated")) {
        let mut costs = vec![0; rules.maps.len() + 1];
        walk(
            grid,
            rules,
            styles,
            &mut Plan::default(),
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
        &mut Plan::default(),
        Mode::Coverage(&mut covered),
        &mut [],
        rules.maps.len(),
    )?;
    Ok(covered)
}

pub(super) fn check(
    grid: &Grid<'_>,
    request: &super::Request<'_>,
    styles: &mut Styles,
) -> Result<()> {
    let mut observed = Plan {
        cells: Some(Vec::new()),
        ..Plan::default()
    };
    walk(
        grid,
        &request.rules,
        styles,
        &mut observed,
        Mode::Check,
        &mut [],
        request.cutoff,
    )?;
    let after = observed.cells.as_deref().unwrap_or_default();
    if request.cells.len() != after.len() {
        return super::super::invalid(format!(
            "ODS conditional formatting changed the populated cells of {}",
            grid.sheet
        ));
    }
    for (&(rect, old), &(pos, new)) in request.cells.iter().zip(after) {
        if rect != pos
            || !same_payload(
                (request.xml, request.spans, old),
                (grid.xml, grid.spans, new),
            )?
        {
            return super::super::invalid(format!(
                "ODS conditional formatting changed a value or formula at {}.{}{}",
                grid.sheet,
                super::super::column_letters(rect.1),
                rect.0 + 1
            ));
        }
    }
    Ok(())
}

fn default_change(
    styles: &mut Styles,
    xml: &str,
    span: &super::Span,
    name: &str,
    changes: &mut Vec<Change>,
) -> Result<()> {
    let ordinary = styles.select(name, "", &Default::default())?;
    if ordinary != name {
        changes.push(splice::assignment(
            xml,
            span,
            "table:default-cell-style-name",
            true,
            &ordinary,
        )?);
    }
    Ok(())
}

fn value_field(key: &str) -> bool {
    key == "table:formula" || key.starts_with("office:") || key == "calcext:value-type"
}

fn cell_text<'a>(
    (xml, spans, i): (&'a str, &'a [super::Span], usize),
) -> impl Iterator<Item = &'a str> {
    super::super::drawing::descendants(spans, i)
        .filter(move |(_, s)| {
            s.parent == Some(i) && s.namespace.as_deref() == Some(super::super::TEXT)
        })
        .map(|(_, s)| &xml[s.start..s.end])
}

// Splitting a run may move its drawings or notes. Only compare actual
// cell values, formulas and their text, once per physical interval.
fn same_payload(
    a: (&str, &[super::Span], usize),
    b: (&str, &[super::Span], usize),
) -> Result<bool> {
    fn tag<'a>((xml, spans, i): (&'a str, &[super::Span], usize)) -> &'a str {
        &xml[spans[i].start..spans[i].tag_end]
    }
    let attrs = |tag: &str| -> Result<_> {
        let (_, mut attrs, _) = super::super::tag_parts(tag)?;
        attrs.retain(|(name, _)| value_field(name));
        Ok(attrs)
    };
    Ok((tag(a) == tag(b) || attrs(tag(a))? == attrs(tag(b))?) && cell_text(a).eq(cell_text(b)))
}

#[cold]
fn walk(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Plan,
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
            edits.edits.push((s.start..s.end, Fragment::deletion()));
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
    let mut maps = super::Assignment::default();
    cuts(&rows, &mut breaks);
    let mut defaults: Vec<(u32, u32, String)> = Vec::new();
    for c in column_runs(xml, spans, table)? {
        let span = &spans[c.span];
        if let Some(name) = attribute(xml, span, DEFAULT)? {
            if !measure && !inspect && rules.reconcile.is_none() && styles.mapped(&name) {
                default_change(styles, xml, span, &name, &mut edits.edits)?;
            }
            defaults.push((c.first, c.first.saturating_add(c.repeat), name));
        }
    }
    let mut extra = String::new();
    let mut replacement = Fragment::empty();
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
        let mut changes = Vec::new();
        let mut copies = Fragment::empty();
        let mut body = String::new();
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
            if measure {
                let mut count = u64::from(next - col) * u64::from(end - first);
                let occupied = if let Some(s) = s {
                    let (_, attrs, empty) = super::super::tag_parts(&xml[s.start..s.tag_end])?;
                    let mut occupied = parent.is_some() || s.local != "table-cell" || !empty;
                    for (key, value) in attrs {
                        if matches!(
                            key.as_str(),
                            "table:number-columns-spanned" | "table:number-rows-spanned"
                        ) {
                            let span = value.trim().parse::<u32>().map_err(|_| {
                                super::super::invalid_error("invalid ODS merge span")
                            })?;
                            count = count.saturating_mul(u64::from(span));
                            occupied = true;
                        }
                        occupied |= key == "table:style-name" || value_field(&key);
                    }
                    occupied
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
            let key = "table:style-name";
            let current = if let Some(cell) = cell {
                let span = &spans[cell.span];
                if let Some(cells) = &mut edits.cells {
                    // Record only populated intervals while reading the assignment.
                    // A style name can itself contain "value" or "formula".
                    let (_, attrs, _) = super::super::tag_parts(&xml[span.start..span.tag_end])?;
                    if attrs.iter().any(|(k, _)| value_field(k))
                        || cell_text((xml, spans, cell.span)).next().is_some()
                    {
                        cells.push(((first, col, end, next), cell.span));
                    }
                    attrs.into_iter().find(|(k, _)| k == key).map(|(_, v)| v)
                } else {
                    attribute(xml, span, key.as_bytes())?
                }
            } else {
                None
            }
            .unwrap_or_default();
            // Keep the same scope for conflict detection, publication and
            // verification. A neighboring rule may itself have stale maps.
            let selected = rules.reconcile.is_none_or(|target| {
                active
                    .iter()
                    .any(|&(lo, hi, i, _)| lo <= col && col <= hi && rules.owners[i] == target)
            });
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
            } else if selected {
                covering(rules, &active, col, &mut maps);
                styles.check(&current, default, &maps.keys);
            }
            if inspect {
                if selected
                    && matches!(mode, Mode::Check)
                    && (styles.inconsistent || (cell.is_none() && !maps.keys.is_empty()))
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
            let name = if selected {
                Some(styles.select(&current, default, &maps)?)
            } else {
                None
            };
            if let (Some(s), Some(cell)) = (s, cell) {
                let at = changes.len();
                if let Some(name) = name
                    && current != name
                {
                    changes.push(splice::assignment(xml, s, key, !current.is_empty(), &name)?);
                }
                let original = col == cell.first && run.is_some_and(|r| first == r.first);
                if !original {
                    for item in super::super::drawing::anchor::objects(grid.spans, cell.span) {
                        changes.push((item.start..item.end, Fragment::deletion()));
                    }
                }
                split(grid, edits, &mut changes, at, cell, next - col, &mut copies)?;
                if cell.first.saturating_add(cell.repeat) == next {
                    if !copies.bytes().is_empty() {
                        changes.push((
                            s.start..s.end,
                            std::mem::replace(&mut copies, Fragment::empty()),
                        ));
                    }
                    ci += 1;
                }
            } else {
                let mut tag = repeated(&blank_cell(), COLS, next - col)?;
                if let Some(name) = name
                    && !name.is_empty()
                {
                    tag = set_attr(&tag, key, Some(&name))?;
                }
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
            if rules.reconcile.is_none()
                && let Some(parent) = parent.as_deref().filter(|name| styles.mapped(name))
            {
                default_change(styles, xml, s, parent, &mut changes)?;
            }
            if let Some((a, b)) = trimmed {
                changes.push((a..b, Fragment::deletion()));
            }
            if !body.is_empty() {
                changes.push(splice::children(
                    xml,
                    s,
                    Fragment::markup(body)?,
                    "</table:table-row>",
                )?);
            }
            split(
                grid,
                edits,
                &mut changes,
                0,
                run,
                end - first,
                &mut replacement,
            )?;
            edits.edits.append(&mut changes);
            if end == run.first.saturating_add(run.repeat) {
                if !replacement.bytes().is_empty() {
                    edits.edits.push((
                        s.start..s.end,
                        std::mem::replace(&mut replacement, Fragment::empty()),
                    ));
                }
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
        edits.edits.push((at..at, Fragment::markup(extra)?));
    }
    Ok(())
}

// Split only where a rule actually crosses a run boundary. On a later
// occurrence the anchor belongs to the first physical copy.
fn split(
    grid: &Grid<'_>,
    plan: &mut Plan,
    changes: &mut Vec<Change>,
    at: usize,
    run: &RowRun,
    n: u32,
    copies: &mut Fragment,
) -> Result<()> {
    let s = &grid.spans[run.span];
    let key = if s.local == "table-row" { ROWS } else { COLS };
    if n == run.repeat {
        return Ok(());
    }
    changes.push(splice::assignment(
        grid.xml,
        s,
        key,
        true,
        &if n == 1 { String::new() } else { n.to_string() },
    )?);
    copies.append(plan.copy(grid.package, s, &mut changes[at..])?);
    changes.truncate(at);
    Ok(())
}
