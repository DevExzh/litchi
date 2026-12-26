//! Intersect physical row and cell runs with rule boundaries. Missing runs
//! are represented by a single empty tail. Full columns use the column default.

use super::super::{MAX_ROWS, RowRun, TABLE, column_runs, layout::compact, set_attr};
use super::{
    Result, Rules, Span, Splice, after_rows, attribute, cell_runs, row_runs, styles::Styles,
};

const ROWS: &str = "table:number-rows-repeated";
const COLS: &str = "table:number-columns-repeated";
const DEFAULT: &[u8] = b"table:default-cell-style-name";

fn repeated(tag: &str, key: &str, n: u32) -> Result<String> {
    set_attr(tag, key, (n > 1).then(|| n.to_string()).as_deref())
}

fn cuts(runs: &[RowRun], boundaries: &mut Vec<u32>) {
    boundaries.push(0);
    boundaries.extend(runs.iter().map(|r| r.first.saturating_add(r.repeat)));
    boundaries.sort_unstable();
    boundaries.dedup();
}

/// A map on the column default also covers cells outside the stored grid.
/// It leaves room for later row insertions, even on a million-row range.
fn defaults(
    xml: &str,
    spans: &[Span],
    table: usize,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Vec<Splice>,
) -> Result<Vec<(u32, u32, String)>> {
    let columns = column_runs(xml, spans, table)?;
    let mut breaks = Vec::new();
    let mut full = Vec::new();
    for &((a, b, c, d), i) in &rules.ranges {
        if a == 0 && c + 1 == MAX_ROWS {
            breaks.extend([b, d + 1]);
            full.push((b, d, i));
        }
    }
    cuts(&columns, &mut breaks);
    let mut defaults = Vec::new();
    let mut index = 0;
    let mut text = String::new();
    for pair in breaks.windows(2) {
        let (left, right) = (pair[0], pair[1]);
        let col = columns.get(index);
        let span = col.map(|c| &spans[c.span]);
        let current = span
            .map(|s| attribute(xml, s, DEFAULT))
            .transpose()?
            .flatten()
            .unwrap_or_default();
        let maps = covering(rules, &full, left);
        let name = styles.select(&current, "", &maps)?;
        if !current.is_empty() {
            defaults.push((left, right, current.clone()));
        }
        let tag = span.map_or("<table:table-column/>", |s| &xml[s.start..s.tag_end]);
        let tag = if current != name {
            set_attr(
                tag,
                "table:default-cell-style-name",
                (!name.is_empty()).then_some(&name),
            )?
        } else {
            tag.to_owned()
        };
        let count = right - left;
        if count != col.map_or(1, |r| r.repeat) {
            text.push_str(&repeated(&tag, COLS, count)?);
        } else {
            text.push_str(&tag);
        }
        if let (Some(c), Some(s)) = (col, span) {
            text.push_str(&xml[s.tag_end..s.end]);
            if right == c.first.saturating_add(c.repeat) {
                if text != xml[s.start..s.end] {
                    edits.push((s.start..s.end, compact(std::mem::take(&mut text))?));
                }
                text.clear();
                index += 1;
            }
        }
    }
    if !text.is_empty() {
        let at = spans[table + 1..]
            .iter()
            .find(|s| {
                s.parent == Some(table)
                    && matches!(
                        s.local.as_str(),
                        "table-row" | "table-rows" | "table-header-rows" | "table-row-group"
                    )
            })
            .map_or_else(|| after_rows(spans, table), |s| s.start);
        edits.push((at..at, text.into_bytes()));
    }
    Ok(defaults)
}

fn covering(rules: &Rules, active: &[(u32, u32, usize)], col: u32) -> String {
    let mut maps = String::new();
    let mut prev = None;
    for &(lo, hi, i) in active {
        if lo <= col && col <= hi && prev != Some(i) {
            maps.push_str(&rules.maps[i]);
            prev = Some(i);
        }
    }
    maps
}

pub(super) fn project(
    xml: &str,
    spans: &[Span],
    table: usize,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let rows = row_runs(xml, spans, table)?;
    let mut breaks = Vec::new();
    for &((top, _, bottom, _), _) in &rules.ranges {
        if top != 0 || bottom + 1 != MAX_ROWS {
            breaks.extend([top, bottom + 1]);
        }
    }
    cuts(&rows, &mut breaks);
    let defaults = defaults(xml, spans, table, rules, styles, edits)?;
    let mut extra = String::new();
    let mut replacement = String::new();
    let mut idx = 0;
    // Only a suffix made entirely of padding can disappear. A blank row
    // between two ranges still counts toward every later address.
    let mut padding = Vec::new();
    for pair in breaks.windows(2) {
        let (first, end) = (pair[0], pair[1]);
        let run = rows.get(idx);
        let row = run.map(|r| &spans[r.span]);
        let cells = match run {
            Some(r) => cell_runs(xml, spans, r.span)?,
            None => Vec::new(),
        };
        let mut boundaries = Vec::new();
        let mut active = Vec::new();
        for &((a, b, c, d), i) in &rules.ranges {
            if a <= first && first <= c {
                if a != 0 || c + 1 != MAX_ROWS {
                    boundaries.extend([b, d + 1]);
                } else if let Some(last) = cells.last() {
                    let end = last.first.saturating_add(last.repeat);
                    boundaries.extend([b.min(end), (d + 1).min(end)]);
                }
                active.push((b, d, i));
            }
        }
        cuts(&cells, &mut boundaries);
        let last = boundaries.last().copied().unwrap_or_default();
        let parent = row
            .map(|r| attribute(xml, r, DEFAULT))
            .transpose()?
            .flatten();
        if parent.is_none() {
            for &(lo, hi, _) in &defaults {
                if active
                    .iter()
                    .any(|&(left, right, _)| lo <= right && left < hi)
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
            let maps = covering(rules, &active, col);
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
            let current = s
                .map(|s| attribute(xml, s, b"table:style-name"))
                .transpose()?
                .flatten()
                .unwrap_or_default();
            let name = styles.select(&current, default, &maps)?;
            let mut tag = s
                .map_or("<table:table-cell/>", |s| &xml[s.start..s.tag_end])
                .to_owned();
            if let Some(s) = s
                && cursor < s.start
            {
                body.push_str(&xml[cursor..s.start]);
            }
            if current != name {
                tag = set_attr(
                    &tag,
                    "table:style-name",
                    (!name.is_empty()).then_some(&name),
                )?;
            }
            if cell.map_or(1, |r| r.repeat) != next - col {
                tag = repeated(&tag, COLS, next - col)?;
            }
            body.push_str(&tag);
            if let (Some(s), Some(cell)) = (s, cell) {
                body.push_str(&xml[s.tag_end..s.end]);
                cursor = s.end;
                if cell.first.saturating_add(cell.repeat) == next {
                    ci += 1;
                }
            }
        }
        if let (Some(s), Some(run)) = (row, run) {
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
                padding.clear();
                idx += 1;
                continue;
            }
            let mut tag = if count == run.repeat {
                ordinary
            } else {
                repeated(&ordinary, ROWS, count)?
            };
            if tag.ends_with("/>") {
                tag.truncate(tag.len() - 2);
                tag.push('>');
            }
            if tag.starts_with("<table:table-row xmlns:table=")
                && count == run.repeat
                && only_padding(&body)
            {
                padding.push(edits.len());
            } else {
                padding.clear();
            }
            replacement.push_str(&tag);
            replacement.push_str(&body);
            replacement.push_str("</table:table-row>");
            if end == run.first.saturating_add(run.repeat) {
                edits.push((s.start..s.end, compact(std::mem::take(&mut replacement))?));
                idx += 1;
            }
        } else {
            let tag = repeated(
                &format!(r#"<table:table-row xmlns:table="{TABLE}">"#),
                ROWS,
                end - first,
            )?;
            extra.push_str(&tag);
            extra.push_str(if body.is_empty() {
                "<table:table-cell/>"
            } else {
                &body
            });
            extra.push_str("</table:table-row>");
        }
    }
    if !extra.is_empty() {
        let at = after_rows(spans, table);
        edits.push((at..at, extra.into_bytes()));
    } else {
        for i in padding {
            edits[i].1.clear();
        }
    }
    Ok(())
}

fn only_padding(body: &str) -> bool {
    body.split_inclusive("/>").all(|cell| {
        cell == "<table:table-cell/>"
            || cell.starts_with("<table:table-cell table:number-columns-repeated=")
                && cell.matches('=').count() == 1
    })
}
