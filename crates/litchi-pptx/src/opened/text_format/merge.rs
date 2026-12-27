//! Resize the rectangle rooted at one physical DrawingML table cell.

use super::{
    Error, Result, TableCells, cell_merge, invalid_property_value, rewrite_properties, tcpr_rank,
};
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

// PowerPoint repeats each span on its whole leading edge.
fn marker(x: u32, y: u32, width: u32, height: u32) -> Merge {
    let inside = x < width && y < height;
    Merge {
        grid_span: if inside && x == 0 { width } else { 1 },
        row_span: if inside && y == 0 { height } else { 1 },
        h_merge: inside && x != 0,
        v_merge: inside && y != 0,
    }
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
        let anchor =
            cell_merge(self.cell(frame, row, column)?.xml, true).map_err(|_| conflict(false))?;
        if anchor.h_merge || anchor.v_merge || anchor.grid_span == 0 || anchor.row_span == 0 {
            return Err(conflict(anchor.v_merge));
        }
        let (w, h) = (anchor.grid_span, anchor.row_span);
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
                let next = marker(x, y, width, height);
                if old != marker(x, y, w, h) {
                    return Err(conflict(y >= h));
                }
                if old == next {
                    continue;
                }
                let width = next.grid_span.to_string();
                let height = next.row_span.to_string();
                let replacement = rewrite_properties(
                    cell,
                    &[
                        (
                            b"gridSpan",
                            (next.grid_span > 1).then_some(width.as_bytes()),
                        ),
                        (b"rowSpan", (next.row_span > 1).then_some(height.as_bytes())),
                        (b"hMerge", next.h_merge.then_some(b"1")),
                        (b"vMerge", next.v_merge.then_some(b"1")),
                    ],
                    &[],
                    tcpr_rank,
                )?;
                self.rewritten.insert(span.clone(), replacement);
                changed = true;
            }
        }
        Ok(changed)
    }
}
