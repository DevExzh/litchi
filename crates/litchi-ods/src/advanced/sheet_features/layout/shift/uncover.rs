//! Calc removes the merge when its first line is deleted. Each surviving
//! covered cell becomes a regular cell with its own style and contents.
//! Moving a covered line out releases just the cells on the moved line.

use super::{Grid, Result, Splice, columns, invalid, put_lines, sf};
use crate::advanced::bounded_append;
pub(super) use crate::worksheet::validation::MAX_CONTENT_XML_BYTES;
use sf::{RowRun, invalid_error};

/// Disjoint intervals on the affected line, each with the exclusive end
/// of its merge along the edit axis. All coordinates precede the edit.
#[derive(Default)]
pub(super) struct Uncover(Vec<(u32, u32, u32)>);

impl Uncover {
    pub(super) fn record(&mut self, start: u32, end: u32, until: u32) {
        self.0.push((start, end, until));
    }

    pub(super) fn sort(&mut self) -> Result<()> {
        self.0.sort_unstable();
        if self.0.windows(2).any(|pair| pair[0].1 > pair[1].0) {
            return invalid("overlapping ODS merges. Unmerge the cells first");
        }
        Ok(())
    }

    pub(super) fn end(&self) -> Option<u32> {
        self.0.iter().map(|b| b.2).max()
    }

    pub(super) fn rows(
        &self,
        grid: &Grid<'_>,
        rows: &[RowRun],
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let mut remaining = MAX_CONTENT_XML_BYTES;
        let refs = edits.len();
        for row in rows {
            let cells = sf::cell_runs(grid.xml, grid.spans, row.span)?;
            rewrite(
                grid,
                row,
                &cells,
                &self.0,
                None,
                &mut remaining,
                (refs, edits),
            )?;
        }
        edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
        Ok(())
    }

    pub(super) fn column_end(&self, row: &RowRun) -> Result<Option<u32>> {
        let i = self.0.partition_point(|&(_, end, _)| end <= row.first);
        let Some(&(start, end, until)) = self.0.get(i) else {
            return Ok(None);
        };
        if start >= row.first.saturating_add(row.repeat) {
            return Ok(None);
        }
        if start > row.first || end < row.first.saturating_add(row.repeat) {
            return Err(split());
        }
        Ok(Some(until))
    }
}

fn split() -> litchi_core::Error {
    invalid_error("a repeated ODS row crosses a merge boundary. Unmerge the cells first")
}

/// A column deletion can cut a repeated covered cell. Fold the cut into
/// that same replacement and tell the line editor when it is already done.
pub(super) fn rewrite(
    grid: &Grid<'_>,
    row: &RowRun,
    cells: &[RowRun],
    bands: &[(u32, u32, u32)],
    cut: Option<u32>,
    remaining: &mut usize,
    (refs, edits): (usize, &mut Vec<Splice>),
) -> Result<bool> {
    let mut removed = false;
    for cell in cells {
        let s = &grid.spans[cell.span];
        if !sf::is_element(s, sf::TABLE, "covered-table-cell") {
            continue;
        }
        let end = cell.first.saturating_add(cell.repeat);
        let mut cursor = cell.first;
        let i = bands.partition_point(|&(_, b, _)| b <= cursor);
        // A covered formula and its cached result can change in the same
        // edit. Apply those splices before changing the cell element name.
        let inner = columns::nested(s, &mut edits[..refs]);
        let piece = |n| grid.fragment(cell, n, "table:number-columns-repeated", inner, true);
        let mut text = String::new();
        for &(a, b, until) in &bands[i..] {
            if a >= end {
                break;
            }
            if until <= row.first {
                continue;
            }
            if until < row.first.saturating_add(row.repeat) {
                return Err(split());
            }
            let start = a.max(cursor);
            if cursor < start {
                bounded_append(&mut text, &piece(start - cursor)?, *remaining)?;
            }
            let skip = cut == Some(start);
            removed |= skip;
            cursor = end.min(b);
            let n = cursor - start - u32::from(skip);
            if n > 0 {
                bounded_append(&mut text, &ordinary(piece(n)?)?, *remaining)?;
            }
        }
        if cursor != cell.first {
            if cursor < end {
                bounded_append(&mut text, &piece(end - cursor)?, *remaining)?;
            }
            // A drawing belongs only to the first occurrence of a run.
            // Splitting its enclosing cell would duplicate or detach it.
            if s.tag_end != s.end
                && sf::drawing::anchor::objects(grid.spans, cell.span)
                    .next()
                    .is_some()
            {
                return invalid("a drawing is inside a covered ODS cell. Unmerge the cells first");
            }
            columns::consume(inner);
            *remaining -= text.len();
            put_lines(edits, s.start..s.end, text)?;
        }
    }
    Ok(removed)
}

/// Change only the element name, including its closing tag when present.
pub(super) fn ordinary(mut xml: String) -> Result<String> {
    let missing = || invalid_error("missing covered ODS cell. Unmerge the cells first");
    let start = xml
        .split([' ', '\t', '\r', '\n', '/', '>'])
        .next()
        .and_then(|name| name.strip_suffix("covered-table-cell"))
        .ok_or_else(missing)?
        .len();
    if !xml.ends_with("/>") {
        let close = xml
            .rfind("covered-table-cell")
            .filter(|&i| i > start)
            .ok_or_else(missing)?;
        xml.replace_range(close..close + "covered-".len(), "");
    }
    xml.replace_range(start..start + "covered-".len(), "");
    Ok(xml)
}
