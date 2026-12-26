//! Intersect physical row and cell runs with rule boundaries. Missing runs
//! are represented by a single empty tail. Excel needs direct maps even on empty cells.

use super::super::{
    RowRun, TABLE, column_runs,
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

// A local namespace declaration identifies padding without changing the
// ODF data model. Any authored attribute makes the row permanent.
pub(super) fn padding_row(tag: &str) -> Result<bool> {
    Ok(tag.contains("xmlns:cfpad=")
        && repeated(tag, ROWS, 1)? == format!(r#"<table:table-row xmlns:cfpad="{TABLE}">"#))
}

fn cuts(runs: &[RowRun], boundaries: &mut Vec<u32>) {
    boundaries.push(0);
    boundaries.extend(runs.iter().map(|r| r.first.saturating_add(r.repeat)));
    boundaries.sort_unstable();
    boundaries.dedup();
}

#[inline(never)]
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

#[cold]
pub(super) fn project(
    grid: &Grid<'_>,
    rules: &Rules,
    styles: &mut Styles,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let Grid {
        xml, spans, table, ..
    } = *grid;
    let rows = row_runs(xml, spans, table)?;
    let mut breaks = Vec::new();
    for &((top, _, bottom, _), _) in &rules.ranges {
        breaks.extend([top, bottom + 1]);
    }
    cuts(&rows, &mut breaks);
    let mut defaults: Vec<(u32, u32, String)> = Vec::new();
    for c in column_runs(xml, spans, table)? {
        let span = &spans[c.span];
        if let Some(name) = attribute(xml, span, DEFAULT)? {
            if styles.mapped(&name) {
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
    // Only a suffix made entirely of padding can disappear. A blank row
    // between two ranges still counts toward every later address.
    let mut padding = Vec::new();
    for part in breaks.windows(2) {
        let (first, end) = (part[0], part[1]);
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
                boundaries.extend([b, d + 1]);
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
            for &(lo, hi, ref name) in &defaults {
                if styles.mapped(name)
                    || active
                        .iter()
                        .any(|&(left, right, _)| lo <= right && left < hi)
                {
                    boundaries.extend([lo.min(last), hi.min(last)]);
                }
            }
            boundaries.sort_unstable();
            boundaries.dedup();
        }
        let mut empty = true;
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
            let key = "table:style-name";
            let current = s
                .map(|s| attribute(xml, s, key.as_bytes()))
                .transpose()?
                .flatten()
                .unwrap_or_default();
            styles.check(&current, default, &maps);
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
                tag = set_attr(&tag, key, (!name.is_empty()).then_some(&name))?;
            }
            if cell.is_none() && next - col != 1 {
                tag = repeated(&tag, COLS, next - col)?;
            }
            empty &= tag == "<table:table-cell/>"
                || tag.starts_with("<table:table-cell table:number-columns-repeated=")
                    && tag.bytes().filter(|b| *b == b'=').count() == 1
                    && tag.ends_with("/>");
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
            } else if count != run.repeat {
                let parts = [
                    (s.start..s.tag_end, tag.as_bytes().to_vec()),
                    (s.tag_end..s.close_start, body.into_bytes()),
                ];
                // The individual cell fragments already omitted every later anchor.
                replacement.push_str(&grid.fragment(run, count, ROWS, &parts, true)?);
            } else {
                replacement.push_str(&tag);
                replacement.push_str(&body);
                replacement.push_str(&xml[s.close_start..s.end]);
            }
            if s.parent == Some(table)
                && empty
                && count == run.repeat
                && padding_row(&tag)?
                && xml[s.tag_end..s.close_start.max(s.tag_end)]
                    .split_inclusive('>')
                    .all(|c| {
                        c.starts_with("<table:table-cell ") && c.ends_with("/>")
                            || c == "<table:table-cell/>"
                    })
            {
                padding.push(edits.len());
            } else {
                padding.clear();
            }
            if end == run.first.saturating_add(run.repeat) {
                edits.push((s.start..s.end, compact(std::mem::take(&mut replacement))?));
                idx += 1;
            }
        } else {
            let tag = repeated(
                &format!(r#"<table:table-row xmlns:cfpad="{TABLE}">"#),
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
