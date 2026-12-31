//! Cell insertions and deletions are published with the exact workbook images.

use super::super::drawing::Block;
use super::{Area, Commit, Edit, RefusalKind, Result, merges, refused, stream, u16_at};
use crate::cell_values::Band;

/// How the neighbors of a rectangular selection move.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CellShift {
    /// Insert cells and move the following columns to the right.
    Right,
    /// Insert cells and move the following rows down.
    Down,
    /// Delete cells and close the gap from the right.
    Left,
    /// Delete cells and close the gap from below.
    Up,
}

impl Edit {
    /// Move cells within the selected rows or columns and commit the workbook.
    ///
    /// # Errors
    ///
    /// Refuses a protected sheet, cells pushed off the grid, and dependencies
    /// that cannot move intact. The original package remains unchanged.
    pub fn shift_cells(self, sheet: usize, area: Area, direction: CellShift) -> Result<Commit> {
        self.shift(sheet, Band::new(area, direction))
    }

    /// Insert or remove whole rows or columns, including their layout.
    ///
    /// The start is zero-based. Right and down insert, left and up remove.
    /// The patch retains the original workbook for undo even when references
    /// become `#REF!` or a shared formula has to be split.
    ///
    /// # Errors
    ///
    /// Refuses invalid spans, protection and dependencies that cannot move intact.
    pub fn shift_lines(
        self,
        sheet: usize,
        start: u16,
        count: u16,
        direction: CellShift,
    ) -> Result<Commit> {
        self.shift(sheet, Band::lines(start, count, direction)?)
    }

    fn shift(mut self, sheet: usize, band: Band) -> Result<Commit> {
        let area = band.area;
        if area.first_row > area.last_row
            || area.first_column > area.last_column
            || area.last_column > 255
        {
            return Err(refused(
                RefusalKind::InvalidValue,
                "expected an XLS cell or range inside A1:IV65536",
            ));
        }
        self.ensure_ready()?;
        let (globals, mut layout) = self.sheet(sheet)?;
        merges::editable(&self.stream, &globals, &layout)?;
        // Remove note objects before another note can move into their cells.
        let mut deleted = Vec::new();
        if !band.insert {
            for (_, r) in layout.tail().filter(|(_, r)| r.kind == stream::NOTE) {
                let bytes = r.payload(&self.stream);
                if bytes.len() < 8 {
                    return Err(blocked("truncated XLS comment"));
                }
                let (row, col) = (u16_at(bytes, 0), u16_at(bytes, 2));
                if area.overlaps(Area::cell(row, col)) {
                    deleted.push((row, col));
                }
            }
        }
        if !deleted.is_empty() {
            for (row, col) in deleted {
                self.remove_note(sheet, row, col)?;
            }
            layout = self.sheet(sheet)?.1;
        }
        // Every moved note has the same displacement.
        let mut notes = std::collections::HashSet::new();
        let (mut dr, mut dc) = (0, 0);
        for record in layout.records.iter().filter(|r| r.kind == stream::NOTE) {
            let bytes = record.payload(&self.stream);
            if bytes.len() < 8 {
                return Err(blocked("truncated XLS comment"));
            }
            let (row, col) = (u16_at(bytes, 0), u16_at(bytes, 2));
            let id = u16_at(bytes, 6);
            let to = band
                .moved(Area::cell(row, col))?
                .ok_or_else(|| blocked("unresolved XLS comment"))?;
            if (row, col) != (to.first_row, to.first_column) {
                if !notes.insert(id) {
                    return Err(blocked("duplicate XLS comment identifier"));
                }
                dr = i32::from(to.first_row) - i32::from(row);
                dc = i32::from(to.first_column) - i32::from(col);
                let reader = self.base.reader_ref()?;
                let index = reader
                    .sheets()
                    .get(sheet)
                    .and_then(crate::SheetMetadata::parsed_worksheet_index)
                    .ok_or_else(|| blocked("comment needs a worksheet"))?;
                let ws = reader.xls_worksheet(index)?;
                let hidden = ws
                    .row_layout(to.first_row)
                    .map_or(ws.layout().empty_rows_hidden(), |r| r.is_hidden());
                let column = ws
                    .column_layout(to.first_column as u8)
                    .is_some_and(|c| c.is_hidden());
                let flags =
                    (u16_at(bytes, 4) & !0x0180) | ((hidden as u16) << 7) | ((column as u16) << 8);
                let p = &mut self.stream[record.start + 4..record.end];
                p[..2].copy_from_slice(&to.first_row.to_le_bytes());
                p[2..4].copy_from_slice(&to.first_column.to_le_bytes());
                p[4..6].copy_from_slice(&flags.to_le_bytes());
            }
        }
        if let Some(mut block) = Block::parse(&self.stream, &layout)? {
            for object in block.objects {
                let Some(at) = object.anchor_at else { continue };
                let p = &mut block.ds[at..at + 18];
                // Excel translates the comment box by the note's displacement,
                // even if its own corners are outside the shifted columns.
                if let Some((0x19, id)) = object.obj {
                    if notes.remove(&id) {
                        // Excel stops the box at the first row or column when
                        // the cell moves closer to the edge than the box can.
                        let dr = dr.max(-i32::from(u16_at(p, 6)));
                        let dc = dc.max(-i32::from(u16_at(p, 2)));
                        for (offset, delta, max) in
                            [(2, dc, 255), (10, dc, 255), (6, dr, 65535), (14, dr, 65535)]
                        {
                            let n = i32::from(u16_at(p, offset)) + delta;
                            if !(0..=max).contains(&n) {
                                return Err(blocked(
                                    "shift would move a comment outside the worksheet",
                                ));
                            }
                            p[offset..offset + 2].copy_from_slice(&(n as u16).to_le_bytes());
                        }
                    }
                } else {
                    let behavior = u16_at(p, 0);
                    if behavior == 3 {
                        continue;
                    }
                    let (row, col) = (u16_at(p, 6), u16_at(p, 2));
                    let a = Area::new(row, col, u16_at(p, 14), u16_at(p, 10));
                    if a.last_column > 255 || (a.first_row, a.first_column) != (row, col) {
                        return Err(blocked("invalid XLS drawing anchor"));
                    }
                    let mut to = band
                        .moved(a)?
                        .ok_or_else(|| blocked("shift would erase a drawing anchor"))?;
                    if behavior == 2 {
                        to.last_row = to
                            .first_row
                            .checked_add(a.last_row - a.first_row)
                            .ok_or_else(|| blocked("shift would move a drawing off the sheet"))?;
                        to.last_column = to.first_column + a.last_column - a.first_column;
                        if to.last_column > 255 {
                            return Err(blocked("shift would move a drawing off the sheet"));
                        }
                    }
                    for (offset, n) in [
                        (2, to.first_column),
                        (10, to.last_column),
                        (6, to.first_row),
                        (14, to.last_row),
                    ] {
                        p[offset..offset + 2].copy_from_slice(&n.to_le_bytes());
                    }
                }
            }
            let mut pos = 0;
            let mut drawing = false;
            for r in &layout.records[block.first..block.end] {
                drawing = r.kind == stream::MSO_DRAWING || (drawing && r.kind == stream::CONTINUE);
                if drawing {
                    let p = &mut self.stream[r.start + 4..r.end];
                    let end = pos + p.len();
                    p.copy_from_slice(&block.ds[pos..end]);
                    pos = end;
                }
            }
        }
        if !notes.is_empty() {
            return Err(blocked("shift cannot locate a comment box"));
        }
        self.step()?;
        crate::cell_values::shift_cells(
            &mut self.stream,
            sheet,
            band,
            &self.base.raw_record_limits()?,
        )?;
        self.commit()
    }
}

fn blocked(reason: &'static str) -> super::Error {
    refused(RefusalKind::UnsupportedOperation, reason)
}
