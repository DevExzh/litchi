//! Grow each crossing span and repeat its perpendicular markers on the new line.

use super::{Grid, Range, Result, invalid, set_attributes, span_value};

impl Grid {
    pub(super) fn inserted_markers(
        &self,
        xml: &[u8],
        (r, c): (usize, usize),
        vertical: bool,
        edits: &mut Vec<(Range<usize>, Vec<u8>)>,
    ) -> Result<String> {
        let Some(next) = self.rows.get(r).and_then(|row| row.cells.get(c)) else {
            return Ok(String::new());
        };
        let (at, span_name, direction) = if vertical {
            (r, b"rowSpan".as_slice(), r#" vMerge="1""#)
        } else {
            (c, b"gridSpan".as_slice(), r#" hMerge="1""#)
        };
        let covered = |v: &super::CellInfo| if vertical { v.v_merge } else { v.h_merge };
        if !covered(next) {
            return Ok(String::new());
        }
        let mut start = at;
        let mut first = next;
        while covered(first) {
            start = start
                .checked_sub(1)
                .ok_or_else(|| invalid("a continuation has no merge anchor"))?;
            first = if vertical {
                &self.rows[start].cells[c]
            } else {
                &self.rows[r].cells[start]
            };
        }
        let n = if vertical {
            first.row_span
        } else {
            first.grid_span
        };
        if n as usize <= at - start || n == u32::MAX {
            return Err(invalid("the merge does not reach its continuation"));
        }
        edits.push((
            first.tag.clone(),
            set_attributes(&xml[first.tag.clone()], &[(span_name, span_value(n + 1))]),
        ));
        let mut attrs = direction.to_owned();
        if vertical && next.grid_span > 1 {
            attrs.push_str(&format!(" gridSpan=\"{}\"", next.grid_span));
        } else if !vertical && next.row_span > 1 {
            attrs.push_str(&format!(" rowSpan=\"{}\"", next.row_span));
        }
        if vertical && next.h_merge {
            attrs.push_str(" hMerge=\"1\"");
        } else if !vertical && next.v_merge {
            attrs.push_str(" vMerge=\"1\"");
        }
        Ok(attrs)
    }
}

use crate::table::Merge;

impl super::CellInfo {
    fn markers(&self) -> Merge {
        Merge {
            grid_span: self.grid_span,
            row_span: self.row_span,
            h_merge: self.h_merge,
            v_merge: self.v_merge,
        }
    }
}

impl Grid {
    pub(super) fn validate_merges(&self, operation: &'static str) -> Result<()> {
        let damaged = || {
            crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                operation,
                "the table's merge spans and covered cells disagree",
            )
        };
        // Each column remembers the first row free of an earlier rectangle.
        // Check the bounds and overlap before walking a span from the file.
        let mut until = vec![0; self.columns.len()];
        for (r, row) in self.rows.iter().enumerate() {
            for (c, cell) in row.cells.iter().enumerate() {
                if until[c] > r {
                    continue;
                }
                let anchor = cell.markers();
                if anchor.h_merge || anchor.v_merge || anchor.grid_span == 0 || anchor.row_span == 0
                {
                    return Err(damaged());
                }
                if anchor.grid_span == 1 && anchor.row_span == 1 {
                    continue;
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
                for y in 0..anchor.row_span {
                    for x in 0..anchor.grid_span {
                        let actual = self.rows[r + y as usize].cells[c + x as usize].markers();
                        if !anchor.accepts(x, y, actual) {
                            return Err(damaged());
                        }
                    }
                }
            }
        }
        Ok(())
    }
}
