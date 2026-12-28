//! Rebuild only merges intersected by a row or column insertion or deletion.
use super::{Change, Grid, Merge, Range, Result, set_attributes, span_value};
use crate::Error;
use litchi_core::edit::RefusalKind;

impl Merge {
    pub(crate) fn write_tag(self, tag: &[u8]) -> Vec<u8> {
        set_attributes(
            tag,
            &[
                (b"gridSpan", span_value(self.grid_span)),
                (b"rowSpan", span_value(self.row_span)),
                (b"hMerge", self.h_merge.then(|| "1".into())),
                (b"vMerge", self.v_merge.then(|| "1".into())),
            ],
        )
    }
}

impl Grid {
    /// Return the new line's coverage and stage only changed surviving tags.
    pub(super) fn reshape_merges(
        &self,
        xml: &[u8],
        change: Change<'_>,
        edits: &mut Vec<(Range<usize>, Vec<u8>)>,
    ) -> Result<Vec<Merge>> {
        let (position, rows, insert, operation) = match change {
            Change::Insert { position, .. } => (position, false, true, "insert_table_column"),
            Change::InsertRow { position, .. } => (position, true, true, "insert_table_row"),
            Change::Remove { column } => (column, false, false, "remove_table_column"),
            Change::RemoveRow { row } => (row, true, false, "remove_table_row"),
            _ => return Ok(Vec::new()),
        };
        let mut added = Vec::new();
        if self
            .rows
            .iter()
            .all(|row| row.cells.iter().all(|cell| cell.merge == Merge::PLAIN))
        {
            return Ok(added);
        }
        if self
            .rows
            .iter()
            .any(|row| row.cells.len() != self.columns.len())
        {
            return Err(Error::refused(
                RefusalKind::UnsupportedContent,
                operation,
                "a merged table's rows do not hold one cell per grid column",
            ));
        }
        let damaged = || {
            Error::refused(
                RefusalKind::UnsupportedTarget,
                operation,
                "the table's merge spans and covered cells disagree",
            )
        };
        // Each column remembers the first row free of an earlier rectangle.
        // Check the bounds and overlap before walking a span from the file.
        let mut until = vec![0; self.columns.len()];
        for (r, row) in self.rows.iter().enumerate() {
            for (c, cell) in row.cells.iter().enumerate() {
                let anchor = cell.merge;
                if until[c] > r || anchor == Merge::PLAIN {
                    continue;
                }
                if anchor.h_merge || anchor.v_merge || anchor.grid_span == 0 || anchor.row_span == 0
                {
                    return Err(damaged());
                }
                let width = anchor.grid_span as usize;
                let height = anchor.row_span as usize;
                if width > until.len() - c
                    || height > self.rows.len() - r
                    || until[c..c + width].iter().any(|&end| end > r)
                {
                    return Err(damaged());
                }
                until[c..c + width].fill(r + height);

                // Insertion at the leading edge shifts the whole rectangle.
                // Deleting the edge promotes its neighbour, including its text.
                let (start, len) = if rows { (r, height) } else { (c, width) };
                let hit = (start + usize::from(insert)..start + len).contains(&position);
                let mut resized = anchor;
                if hit {
                    let span = if rows {
                        &mut resized.row_span
                    } else {
                        &mut resized.grid_span
                    };
                    *span = if insert {
                        span.checked_add(1).ok_or_else(damaged)?
                    } else {
                        *span - 1
                    };
                }
                for y in 0..anchor.row_span {
                    for x in 0..anchor.grid_span {
                        let (i, j) = (r + y as usize, c + x as usize);
                        let cell = &self.rows[i].cells[j];
                        if !anchor.accepts(x, y, cell.merge) {
                            return Err(damaged());
                        }
                        let at = if rows { i } else { j };
                        if !hit || (!insert && at == position) {
                            continue;
                        }
                        let shift = !insert && at > position;
                        let next = resized
                            .marker(x - u32::from(shift && !rows), y - u32::from(shift && rows));
                        if insert && at == position {
                            // Both the inserted line and the one it precedes
                            // are continuations in the direction of insertion.
                            if added.is_empty() {
                                added.resize(
                                    if rows {
                                        self.columns.len()
                                    } else {
                                        self.rows.len()
                                    },
                                    Merge::PLAIN,
                                );
                            }
                            added[if rows { j } else { i }] = next;
                        }
                        if next != cell.merge {
                            edits.push((cell.tag.clone(), next.write_tag(&xml[cell.tag.clone()])));
                        }
                    }
                }
            }
        }
        Ok(added)
    }
}
