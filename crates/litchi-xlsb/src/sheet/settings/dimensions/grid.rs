//! Edit whole lines in BIFF12 streams without serializing the cell values.

mod formulas;
mod records;
mod reorder;

use super::{
    Edit, Encoder, Error, Limits, Records, Result, column_slot, emit, height, kind,
    read_u32_le_at as get, row_slot, width,
};
use crate::binary_index::is_cell_kind;
use crate::package::formula::Context;
use crate::part_edit::{LinkPolicy, exclusively_owned};
use litchi_core::edit::RefusalKind;
use litchi_sheet::{COLUMNS, ROWS};

/// One new row or column.
#[derive(Debug, Default, Clone, Copy)]
pub struct Line {
    /// Row height in twips or column width in 256ths of a character.
    pub size: Option<u16>,
    /// Hide this line.
    pub hidden: bool,
    /// For rows, the number of explicit blank cells starting in column A.
    pub cells: u32,
}

#[cold]
fn refused(reason: &'static str) -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "edit worksheet grid",
        reason,
    )
}

fn outside() -> Error {
    refused("the edit would move content outside the worksheet")
}

fn put(data: &mut [u8], at: usize, value: u32) -> Result<()> {
    data.get_mut(at..at + 4)
        .ok_or(Error::InvalidFormat("short worksheet coordinate"))?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Action {
    Insert,
    Delete,
    Move(u32),
}

struct Shift<'a> {
    rows: bool,
    at: u32,
    count: u32,
    sheet: usize,
    limits: Limits,
    context: &'a Context,
    action: Action,
}

impl Edit {
    /// Insert consecutive blank rows or columns before zero-based position `at`.
    ///
    /// # Errors
    /// Refuses out-of-grid content or dependencies that cannot move together.
    pub fn insert_lines(
        &mut self,
        sheet: usize,
        rows: bool,
        at: u32,
        lines: &[Line],
    ) -> Result<()> {
        let count = u32::try_from(lines.len()).map_err(|_error| outside())?;
        self.shift(sheet, rows, at, count, Action::Insert, lines)
            .map(|_| ())
    }

    /// Delete a consecutive interval at a zero-based position.
    ///
    /// # Errors
    /// Refuses a dependency that cannot be shifted or removed safely.
    pub fn delete_lines(&mut self, sheet: usize, rows: bool, at: u32, count: u32) -> Result<bool> {
        self.shift(sheet, rows, at, count, Action::Delete, &[])
    }

    /// Move one row or column to its zero-based final position on the same sheet.
    ///
    /// # Errors
    /// Refuses a move that would split a range or separate dependent records.
    pub fn move_line(&mut self, sheet: usize, rows: bool, at: u32, to: u32) -> Result<bool> {
        if to >= if rows { ROWS } else { COLUMNS } {
            return Err(outside());
        }
        self.shift(sheet, rows, at, 1, Action::Move(to), &[])
    }

    fn shift(
        &mut self,
        sheet: usize,
        rows: bool,
        at: u32,
        count: u32,
        action: Action,
        lines: &[Line],
    ) -> Result<bool> {
        let book = self.staged.workbook()?;
        let shift = Shift {
            rows,
            action,
            at,
            count,
            sheet,
            limits: self.staged.raw_limits(),
            context: &book.formula_context,
        };
        if count == 0
            || count > shift.limit().saturating_sub(at)
            || lines.iter().any(|line| {
                line.cells > if rows { COLUMNS } else { 0 }
                    || !rows && line.size.is_some_and(|v| v > 255 * 256)
            })
        {
            return Err(outside());
        }
        // A run of blank cells can exceed the part or history ceiling even
        // though each row fits individually. Check the lower bound up front.
        let bytes = lines.iter().fold(0usize, |n, line| {
            n.saturating_add(19 + 10 * line.cells as usize)
        });
        if bytes > crate::cell_values::Limits::DEFAULT.source_bytes()
            || self
                .options
                .max_snapshot_bytes_value()
                .is_some_and(|n| bytes > n)
        {
            return Err(refused(
                "inserted lines exceed the worksheet or history limit",
            ));
        }
        let mut candidate = self.clone();
        let changed = shift.apply(&mut candidate, lines)?;
        if changed {
            *self = candidate;
        }
        Ok(changed)
    }
}

impl Shift<'_> {
    fn limit(&self) -> u32 {
        if self.rows { ROWS } else { COLUMNS }
    }

    fn removed(&self, n: u32) -> bool {
        self.action == Action::Delete && (self.at..self.at + self.count).contains(&n)
    }

    fn interval(&self, a: u32, b: u32) -> Result<Option<(u32, u32)>> {
        if let Action::Move(to) = self.action {
            let (lo, hi) = (self.at.min(to), self.at.max(to));
            if b < lo || hi < a || (a <= lo && b >= hi) {
                return Ok(Some((a, b)));
            }
            if a == b && a == self.at {
                return Ok(Some((to, to)));
            }
            if a < lo || b > hi || (a..=b).contains(&self.at) {
                return Err(refused("the move would split a referenced range"));
            }
            return Ok(Some(if to > self.at {
                (a - 1, b - 1)
            } else {
                (a + 1, b + 1)
            }));
        }
        Ok(litchi_sheet::grid::interval(
            (a, b),
            self.at,
            self.count,
            self.action == Action::Insert,
            &[],
        ))
    }

    fn point(&self, n: u32) -> Result<u32> {
        self.interval(n, n)?
            .map(|p| p.0)
            .filter(|&p| p < self.limit())
            .ok_or_else(outside)
    }

    fn apply(&self, edit: &mut Edit, lines: &[Line]) -> Result<bool> {
        let staged = &mut edit.staged;
        let owner = staged.worksheet(self.sheet)?;
        let main = staged.opc().main_document_part()?.partname().clone();
        let mut tables = Vec::new();
        for rel in staged.opc().get_part(&owner)?.rels().iter() {
            match rel.reltype().rsplit('/').next().unwrap_or_default() {
                "printerSettings" | "hyperlink" | "xlBinaryIndex" => {},
                "table" => {
                    let table = rel.target_partname()?;
                    if staged.opc().get_part(&table)?.content_type()
                        != "application/vnd.ms-excel.table"
                    {
                        return Err(refused("unrecognized table part"));
                    }
                    tables.push(table);
                },
                "comments" | "vmlDrawing" => {
                    return Err(refused("cannot shift comments or VML anchors"));
                },
                _ => return Err(refused("cannot shift a linked worksheet object")),
            }
        }
        let mut parts = Vec::new();
        for part in staged.opc().iter_parts() {
            let uri = part.partname();
            let content = part.content_type();
            if content == crate::volatile_dependencies::CONTENT_TYPE {
                return Err(refused("cannot shift volatile dependency references"));
            }
            let worksheet = content == "application/vnd.ms-excel.worksheet";
            if worksheet || uri == &main || content == "application/vnd.ms-excel.table" {
                let local =
                    uri.is_equivalent_to(&owner) || tables.iter().any(|t| t.is_equivalent_to(uri));
                parts.push((uri.clone(), worksheet, local));
            } else if [
                "chart",
                "pivot",
                "revisionLog",
                "slicer",
                "macrosheet",
                "dialogsheet",
                "tableSingleCells",
                "controlproperties",
            ]
            .iter()
            .any(|k| content.contains(k))
            {
                return Err(refused(
                    "cannot shift references in a chart, pivot, revision or linked object",
                ));
            }
        }
        if !parts.iter().any(|(_, ws, local)| *ws && *local) {
            return Err(refused("unrecognized worksheet part"));
        }
        let mut changed = false;
        let mut strings = 0;
        for (uri, ws, local) in parts {
            let data = staged.blob(&uri)?;
            let mut out = self.rewrite(data, local, &mut strings)?;
            if ws && local {
                match self.action {
                    Action::Insert => out = self.insert(&out, lines)?,
                    Action::Delete => {
                        super::outline_max(
                            &mut out,
                            self.limits,
                            if self.rows {
                                kind::ROW_HDR
                            } else {
                                kind::COL_INFO
                            },
                        )?;
                    },
                    Action::Move(to) => self.reorder(&mut out, to)?,
                }
            }
            if out != data {
                changed = true;
                if !exclusively_owned(staged.opc(), [&uri], LinkPolicy::Exclusive)? {
                    return Err(refused("cannot shift a shared workbook part"));
                }
                if ws {
                    staged.replace_worksheet(&uri, out)?;
                } else {
                    staged.replace_blob(&uri, out)?;
                }
            }
        }
        if changed {
            if strings != 0 {
                let worksheets =
                    crate::cell_values::scalar_sst::sheet_uris(staged.workbook()?.as_ref())?;
                staged.update(|opc| {
                    crate::cell_values::scalar_sst::reconcile_parts(
                        worksheets,
                        opc,
                        crate::cell_values::Limits::DEFAULT,
                        -strings,
                    )
                })?;
            }
            let mut r = Records::new(staged.blob(&main)?, self.limits);
            while let Some(record) = r.next() {
                let record = record?;
                if record.kind() == kind::CALC_PROP {
                    let mut bytes = staged.blob(&main)?.to_vec();
                    let offset = r.offset() - record.len();
                    *bytes[offset..r.offset()].get_mut(24).ok_or_else(outside)? |= 1;
                    staged.replace_blob(&main, bytes)?;
                    break;
                }
            }
            edit.remove_calculation_chain()?;
        }
        Ok(changed)
    }

    fn insert(&self, data: &[u8], lines: &[Line]) -> Result<Vec<u8>> {
        let slot = if self.rows {
            row_slot(data, self.limits, self.at)?
        } else {
            column_slot(data, self.limits, self.at)?
                .ok_or_else(|| refused("cannot insert into overlapping columns"))?
        };
        let mut out = Vec::with_capacity(data.len());
        out.extend_from_slice(&data[..slot.span.start]);
        let mut writer = Encoder::new(&mut out, self.limits);
        if slot.wrap {
            writer.write_record(kind::BEGIN_COL_INFOS, &[])?;
        }
        let mut end = slot.span.start;
        let split = if !self.rows && !slot.payload.is_empty() {
            let col: [u8; 18] = slot
                .payload
                .try_into()
                .map_err(|_error| refused("unexpected column layout"))?;
            let first = get(&col, 0)?;
            if first < self.at {
                emit(&mut writer, col, first, self.at - 1)?;
            }
            end = slot.span.end;
            Some(col)
        } else {
            None
        };
        for (i, line) in (self.at..).zip(lines) {
            if self.rows {
                let mut header = [0; 17];
                put(&mut header, 0, i)?;
                height(&mut header, line.size, slot.default)?;
                if line.hidden {
                    header[11] |= 16;
                }
                let mut bytes = header[..13].to_vec();
                let cols = (0..line.cells).collect();
                crate::cell_values::worksheet::append_spans(&mut bytes, Some(&cols))?;
                writer.write_record(kind::ROW_HDR, &bytes)?;
                for n in 0..line.cells {
                    let mut cell = [0; 8];
                    put(&mut cell, 0, n)?;
                    writer.write_record(kind::CELL_BLANK, &cell)?;
                }
            } else {
                let mut col = [0; 18];
                width(&mut col, line.size, slot.default, true);
                col[16] |= u8::from(line.hidden);
                emit(&mut writer, col, i, i)?;
            }
        }
        if let Some(col) = split
            && self.at + self.count < COLUMNS
        {
            emit(&mut writer, col, self.at + self.count, get(&col, 4)?)?;
        }
        if slot.wrap {
            writer.write_record(kind::END_COL_INFOS, &[])?;
        }
        out.extend_from_slice(&data[end..]);
        // Explicit blank cells contribute to the used range, even when
        // inserted before the first previously stored row.
        if let Some(first) = lines.iter().position(|line| line.cells != 0) {
            let last = lines
                .iter()
                .rposition(|line| line.cells != 0)
                .unwrap_or(first);
            let cols = lines.iter().map(|v| v.cells).max().unwrap_or(1);
            let mut records = Records::new(&data[..slot.span.start], self.limits);
            while let Some(record) = records.next() {
                let r = record?;
                if r.kind() == kind::WS_DIM {
                    let p = &mut out[records.offset() - r.len()..records.offset()];
                    put(p, 0, get(p, 0)?.min(self.at + first as u32))?;
                    put(p, 4, get(p, 4)?.max(self.at + last as u32))?;
                    put(p, 8, 0)?;
                    put(p, 12, get(p, 12)?.max(cols - 1))?;
                    break;
                }
            }
        }
        Ok(out)
    }
}
