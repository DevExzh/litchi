//! Reorder whole sibling elements, retaining row and column IDs, dimensions,
//! cell contents, relationships and producer extensions.
use super::{Grid, Merge, Range, Result, Splice};
use crate::{Error, table::Axis};
use litchi_core::edit::RefusalKind;

impl Grid {
    pub(super) fn reorder(
        &self,
        xml: &[u8],
        axis: Axis,
        from: usize,
        to: usize,
    ) -> Result<Option<Splice>> {
        let rows = axis == Axis::Row;
        let (height, width) = (self.rows.len(), self.columns.len());
        let count = if rows { height } else { width };
        if from >= count || to >= count {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "move_table_line",
                "choose an existing row or column position",
            ));
        }
        if from == to {
            return Ok(None);
        }
        let conflict = || {
            Error::refused(
                RefusalKind::UnsupportedContent,
                "move_table_line",
                "the move would break a merged range or an uneven table grid. Split the range or align the cells first",
            )
        };
        if self.rows.iter().any(|row| row.cells.len() != width) {
            return Err(conflict());
        }
        Merge::visit_rectangles(
            height,
            width,
            &|r, c| Some(self.rows[r].cells[c].merge),
            &mut |r, c, merge| {
                let (start, span) = if rows {
                    (r, merge.row_span)
                } else {
                    (c, merge.grid_span)
                };
                if span > 1 {
                    let covered = start + 1..start + span as usize;
                    // A continuation may exchange positions with others of the same
                    // merge. A line from outside cannot be inserted between them.
                    let gap = to + usize::from(from < to);
                    if from == start
                        || (covered.contains(&from) && !covered.contains(&to))
                        || (!covered.contains(&from) && covered.contains(&gap))
                    {
                        return None;
                    }
                }
                Some(())
            },
        )
        .ok_or_else(conflict)?;
        let mut out = xml.to_owned();
        let mut shift = |a: &Range<usize>, b: &Range<usize>| {
            if from < to {
                out[a.start..b.end].rotate_left(a.len());
            } else {
                out[b.start..a.end].rotate_right(a.len());
            }
        };
        if rows {
            shift(&self.rows[from].span, &self.rows[to].span);
        } else {
            shift(&self.columns[from].0, &self.columns[to].0);
            for row in &self.rows {
                shift(&row.cells[from].span, &row.cells[to].span);
            }
        }
        Ok(Some(Splice {
            xml: out,
            inserted: None,
        }))
    }
}
