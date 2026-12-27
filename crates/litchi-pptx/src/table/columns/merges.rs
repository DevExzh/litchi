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
