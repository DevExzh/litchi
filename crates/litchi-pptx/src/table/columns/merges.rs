//! Rebuild only merges intersected by a row or column insertion or deletion.
use super::{Change, Grid, Merge, Range, Result};
use crate::Error;
use litchi_core::edit::RefusalKind;

impl Merge {
    pub(crate) fn write_tag(self, tag: &[u8]) -> Vec<u8> {
        litchi_opc::xml_attributes::start_tag::set_numbers(
            tag,
            &mut [
                (b"gridSpan", (self.grid_span > 1).then_some(self.grid_span)),
                (b"rowSpan", (self.row_span > 1).then_some(self.row_span)),
                (b"hMerge", self.h_merge.then_some(1)),
                (b"vMerge", self.v_merge.then_some(1)),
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
        Merge::visit_rectangles(
            self.rows.len(),
            self.columns.len(),
            &|r, c| Some(self.rows[r].cells[c].merge),
            &mut |r, c, anchor| {
                let width = anchor.grid_span as usize;
                let height = anchor.row_span as usize;
                // Insertion at the leading edge shifts the whole rectangle.
                // Deleting the edge promotes its neighbour, including its text.
                let (start, len) = if rows { (r, height) } else { (c, width) };
                if !(start + usize::from(insert)..start + len).contains(&position) {
                    return Some(());
                }
                let mut resized = anchor;
                let span = if rows {
                    &mut resized.row_span
                } else {
                    &mut resized.grid_span
                };
                *span = if insert {
                    span.checked_add(1)?
                } else {
                    *span - 1
                };
                for y in 0..anchor.row_span {
                    for x in 0..anchor.grid_span {
                        let (i, j) = (r + y as usize, c + x as usize);
                        let cell = &self.rows[i].cells[j];
                        let at = if rows { i } else { j };
                        if !insert && at == position {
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
                Some(())
            },
        )
        .ok_or_else(damaged)?;
        Ok(added)
    }
}
