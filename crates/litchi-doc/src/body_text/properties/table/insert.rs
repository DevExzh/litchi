//! A table with shared or per-row widths and plain cell text.
use super::{
    Edit, Error, INVALID, Refusal, Result, Storage, TableValue as V, format_copy, op, twips,
};
use crate::body_text::{has_structural_content, text_revision_intersects};
use crate::writer::tap::{TableCell, TableRow, generate_row_sprms};

impl Edit {
    pub(crate) fn insert_table(
        &mut self,
        before: Option<litchi_core::Position>,
        rows: usize,
        columns: usize,
        data: &[Vec<&str>],
        values: &[V],
    ) -> Result<()> {
        self.ensure_structural_capacity()?;
        let end = self.editor.main_story_cp_len();
        let at = match before {
            Some(position) => self.body_paragraph_range(position)?.0,
            None => end,
        };
        if rows == 0 || !(1..=63).contains(&columns) || data.len() > rows || at > end {
            return Err(INVALID);
        }
        let mut length = rows
            .saturating_mul(columns + 1)
            .saturating_add(usize::from(at == end));
        for cells in data {
            if cells.len() > columns || cells.iter().any(|s| has_structural_content(s)) {
                return Err(INVALID);
            }
            for s in cells {
                length = length.saturating_add(s.encode_utf16().count());
            }
        }
        self.ensure_replacement_capacity(length)?;
        if text_revision_intersects(
            &self.editor,
            at.saturating_sub(1),
            end.min(at.saturating_add(1)),
        )? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        // Adjacent rows at the same depth would form a single table.
        if at != 0 && self.editor.main_units(at - 1, at).map_err(Error::Invalid)? != [13] {
            return Err(Error::Refused(Refusal::ComplexTableCell));
        }
        let mut cell = vec![0, 0];
        cell.extend(op::SPRM_P_F_IN_TABLE.to_le_bytes());
        cell.push(1);
        cell.extend(op::SPRM_P_ITAP.to_le_bytes());
        cell.extend(1i32.to_le_bytes());
        let mut marks = Vec::new();
        if let Some((slot, V::RowWidths(grids))) = values
            .iter()
            .enumerate()
            .find(|(_, v)| matches!(v, V::RowWidths(_)))
        {
            if grids.len() != rows || grids.iter().map(Vec::len).max() != Some(columns) {
                return Err(INVALID);
            }
            let mut common = values[..slot].to_vec();
            common.push(V::Columns(Vec::new()));
            common.extend_from_slice(&values[slot + 1..]);
            for (i, widths) in grids.iter().enumerate() {
                let n = widths.len();
                if n == 0 || data.get(i).is_some_and(|r| r.len() > n) {
                    return Err(INVALID);
                }
                common[slot] = V::Columns(widths.clone());
                marks.push((n, row_mark(n, &cell, &common)?));
            }
        } else {
            marks.push((columns, row_mark(columns, &cell, values)?));
        }
        let mut units = Vec::with_capacity(length);
        for r in 0..rows {
            for c in 0..marks.get(r).unwrap_or(&marks[0]).0 {
                if let Some(text) = data.get(r).and_then(|cells| cells.get(c)) {
                    units.extend(text.encode_utf16());
                }
                units.push(7);
            }
            units.push(7);
        }
        if at == end {
            units.push(13);
        }
        let length = units.len();
        self.editor
            .insert_table_block(at, units, &cell, &marks)
            .map_err(Error::Invalid)?;
        self.replacement_units += length;
        self.auxiliary_changed = true;
        self.auxiliary_operations += 1;
        Ok(())
    }
}

fn row_mark(columns: usize, cell: &[u8], values: &[V]) -> Result<Vec<u8>> {
    let mut row = TableRow {
        cells: vec![TableCell::default(); columns],
        ..Default::default()
    };
    let mut width = 9360;
    let mut widths = None;
    for (i, value) in values.iter().enumerate() {
        if values[..i].iter().any(|prev| super::overlaps(prev, value)) {
            return Err(INVALID);
        }
        match value {
            V::Width(w) => {
                width = i32::from(*w);
                row.preferred_width = Some(twips(*w));
            },
            V::PercentWidth(w) => row.preferred_width = Some(super::width::percentage(*w)),
            V::Columns(ws) if ws.len() == columns => widths = Some(ws),
            V::Align(_)
            | V::AutoFit(_)
            | V::Indent(_)
            | V::CellSpacing(_)
            | V::Padding(..)
            | V::Border(..) => {},
            _ => return Err(INVALID),
        }
    }
    let count = i32::try_from(columns).map_err(|_error| INVALID)?;
    let edge = |c: i32| width * c / count;
    for (i, cell) in row.cells.iter_mut().enumerate() {
        let n = i32::try_from(i).map_err(|_error| INVALID)?;
        let w = widths.map_or_else(|| edge(n + 1) - edge(n), |ws| i32::from(ws[i]));
        if w <= 0 {
            return Err(INVALID);
        }
        cell.width = u16::try_from(w).map_err(|_error| INVALID)?;
    }
    let mut mark = cell.to_vec();
    mark.extend(op::SPRM_P_F_TTP.to_le_bytes());
    mark.push(1);
    let mut tap = generate_row_sprms(&row).map_err(|_error| INVALID)?;
    // Wide grids leave no room for direct formatting on the same page.
    // The optional TC80s here contain only widths already in the grid
    // ([MS-DOC] 2.9.321). Keep the grid and drop the redundant array.
    if columns > 16 {
        let offset = super::records_of(&tap)?
            .iter()
            .find(|s| s.opcode == op::SPRM_T_DEF_TABLE)
            .ok_or(INVALID)?
            .offset;
        let size = 4 + 2 * columns;
        tap.truncate(offset + 3 + size);
        let size = u16::try_from(size).map_err(|_error| INVALID)?;
        tap[offset + 2..offset + 4].copy_from_slice(&size.to_le_bytes());
    }
    let edited = format_copy(
        tap.clone(),
        None,
        values,
        columns,
        None,
        None,
        Storage::Inline,
    )?;
    mark.extend(if edited.is_empty() { tap } else { edited });
    if mark.len() > super::super::MAX_PAPX_BYTES {
        return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
    }
    Ok(mark)
}
