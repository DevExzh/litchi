//! Resize the rectangle rooted at one physical DrawingML table cell.

use super::{Error, Result, TableCells, cell_merge, expanded, invalid_property_value};
use crate::table::Merge;
use litchi_core::edit::RefusalKind;

fn refused(kind: RefusalKind, vertical: bool, reason: &'static str) -> Error {
    Error::refused(
        kind,
        if vertical {
            "merge_table_rows"
        } else {
            "merge_table_columns"
        },
        reason,
    )
}

impl TableCells {
    pub(super) fn merge(
        &mut self,
        frame: &[u8],
        row: usize,
        column: usize,
        columns: u16,
        rows: u16,
        touched: &mut usize,
    ) -> Result<bool> {
        if columns == 0 || rows == 0 {
            return Err(invalid_property_value("invalid table merge dimensions"));
        }
        let (width, height) = (u32::from(columns), u32::from(rows));
        let conflict = |vertical| {
            refused(
                RefusalKind::UnsupportedProperty,
                vertical,
                "the requested merge overlaps another merge or inconsistent cell markers",
            )
        };
        // Only merge requests need a coverage check. Subsequent edits in
        // this batch validate their own changes against the staged cells.
        if !self.checked_merges {
            if memchr::memmem::find(frame, b"Span").is_some() {
                let grid = &self.index.rows;
                let count = grid.first().map_or(0, |row| row.cells.len());
                if grid.iter().any(|row| row.cells.len() != count) {
                    return Err(conflict(false));
                }
                Merge::visit_rectangles(
                    grid.len(),
                    count,
                    &|r, c| {
                        let cell = &frame[grid[r].cells[c].clone()];
                        if cell.starts_with(b"<a:tc>") {
                            Some(Merge::PLAIN)
                        } else {
                            cell_merge(cell, true).ok()
                        }
                    },
                    &mut |_, _, _| Some(()),
                )
                .ok_or_else(|| conflict(false))?;
            }
            self.checked_merges = true;
        }
        let anchor =
            cell_merge(self.cell(frame, row, column)?.xml, true).map_err(|_| conflict(false))?;
        if anchor.h_merge || anchor.v_merge || anchor.grid_span == 0 || anchor.row_span == 0 {
            return Err(conflict(anchor.v_merge));
        }
        let (w, h) = (anchor.grid_span, anchor.row_span);
        let resized = Merge {
            grid_span: width,
            row_span: height,
            ..anchor
        };
        // Visit just the union, including cells released by a shrinking merge.
        let area = u64::from(w) * u64::from(h) + u64::from(width) * u64::from(height)
            - u64::from(w.min(width)) * u64::from(h.min(height));
        *touched = touched.saturating_add(usize::try_from(area).unwrap_or(usize::MAX));
        if *touched > 100_000 {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(
                    crate::opened::CodecLimitKind::ShapeProperties,
                ),
                observed: *touched,
                maximum: 100_000,
            });
        }
        let mut changed = false;
        for y in 0..height.max(h) {
            let Some(target) = self.index.rows.get(row.saturating_add(y as usize)) else {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    true,
                    "the merge extends past the last table row",
                ));
            };
            let end = if y >= h {
                width
            } else if y >= height {
                w
            } else {
                w.max(width)
            };
            for x in 0..end {
                let Some(span) = target.cells.get(column.saturating_add(x as usize)) else {
                    return Err(refused(
                        RefusalKind::InvalidValue,
                        false,
                        "the merge extends past the last table column",
                    ));
                };
                let cell = self
                    .rewritten
                    .get(span)
                    .map_or(&frame[span.clone()], Vec::as_slice);
                let old = cell_merge(cell, true).map_err(|_| conflict(y >= h))?;
                if !anchor.accepts(x, y, old) {
                    return Err(conflict(y >= h));
                }
                let next = resized.marker(x, y);
                if anchor == resized || old == next {
                    continue;
                }
                let end = expanded::start_tag_end(cell)?;
                let mut replacement = next.write_tag(&cell[..end]);
                replacement.extend_from_slice(&cell[end..]);
                self.rewritten.insert(span.clone(), replacement);
                changed = true;
            }
        }
        Ok(changed)
    }
}
