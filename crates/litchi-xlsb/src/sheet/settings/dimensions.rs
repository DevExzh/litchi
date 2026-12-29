//! Row and column edits on the original worksheet stream.

mod grid;
pub use grid::{FormulaResult, Line, OutdatedResult, ResultCell};
mod resize;
pub use resize::Resize;

use super::{Edit, Encoder, Error, Limits, Records, Result, kind};
use crate::part_edit::splice;
use litchi_core::binary::{read_u16_le_at, read_u32_le_at};
use litchi_sheet::{Column, Row};
use std::ops::Range;

mod order;

/// Partial layout of one worksheet row or column.
#[derive(Debug, Default)]
pub struct Layout {
    /// Height in twips or width in 256ths of a character. `Some(None)` restores the sheet default.
    pub size: Option<Option<u16>>,
    /// Hide or show the dimension.
    pub hidden: Option<bool>,
    /// Grouping level from zero through seven.
    pub outline: Option<u8>,
    /// Collapse or expand the group.
    pub collapsed: Option<bool>,
}

fn flag(byte: &mut u8, mask: u8, value: Option<bool>) {
    if let Some(on) = value {
        *byte = (*byte & !mask) | if on { mask } else { 0 };
    }
}

impl Layout {
    fn group(&self, flags: &mut u8, mask: u8) -> Result<()> {
        if let Some(level) = self.outline {
            if level > 7 {
                return Err(Error::InvalidFormat("outline level exceeds seven"));
            }
            *flags = (*flags & !7) | level;
        }
        flag(flags, mask, self.collapsed);
        Ok(())
    }
}

struct Slot<'a> {
    span: Range<usize>,
    payload: &'a [u8],
    default: u16,
    wrap: bool,
}

// A worksheet can have several column blocks. Keep the first matching span
// (as the reader does), but verify ordering through the last block.
fn column_slot(data: &[u8], limits: Limits, index: u32) -> Result<Option<Slot<'_>>> {
    let mut default = 8 * 256;
    let mut previous = None;
    let mut found = None;
    let mut next = None;
    let mut end = None;
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        let bytes = record.payload();
        let start = record.offset();
        match record.kind() {
            kind::WS_FMT_INFO => {
                default = u16::try_from(read_u32_le_at(bytes, 0)?)
                    .unwrap_or(read_u16_le_at(bytes, 4)?.saturating_mul(256));
            },
            kind::COL_INFO => {
                let first = read_u32_le_at(bytes, 0)?;
                let last = read_u32_le_at(bytes, 4)?;
                if previous.is_some_and(|col| first <= col) {
                    return Ok(None);
                }
                previous = Some(last);
                if (first..=last).contains(&index) {
                    found.get_or_insert((start..records.offset(), bytes));
                } else if first > index {
                    next.get_or_insert(start);
                }
            },
            kind::END_COL_INFOS => end = Some(start),
            kind::BEGIN_SHEET_DATA => {
                let at = next.or(end).unwrap_or(start);
                let wrap = found.is_none() && end.is_none();
                let (span, payload) = found.unwrap_or((at..at, &[]));
                return Ok(Some(Slot {
                    span,
                    payload,
                    default,
                    wrap,
                }));
            },
            _ => {},
        }
    }
    Err(Error::InvalidFormat("missing worksheet data boundary"))
}

fn row_slot(data: &[u8], limits: Limits, index: u32) -> Result<Slot<'_>> {
    let mut default = 300;
    let mut prefix = None;
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        let start = record.offset();
        let bytes = record.payload();
        // The compatibility block immediately before a row header holds the
        // row's text descent. Keep the entire prefix on its original row.
        let at = match record.kind() {
            kind::ROW_HDR => {
                let row = read_u32_le_at(bytes, 0)?;
                if row == index {
                    return Ok(Slot {
                        span: start..records.offset(),
                        payload: bytes,
                        default,
                        wrap: false,
                    });
                }
                if row < index {
                    prefix = None;
                    continue;
                }
                match prefix {
                    Some((at, kind::AC_END)) => at,
                    _ => start,
                }
            },
            kind::END_SHEET_DATA => start,
            current => {
                if current == kind::WS_FMT_INFO {
                    default = read_u16_le_at(bytes, 6)?;
                }
                prefix = match (current, prefix) {
                    (kind::AC_BEGIN, _) => Some((start, current)),
                    (kind::RW_DESCENT, Some((at, kind::AC_BEGIN)))
                    | (kind::AC_END, Some((at, kind::RW_DESCENT))) => Some((at, current)),
                    _ => None,
                };
                continue;
            },
        };
        return Ok(Slot {
            span: at..at,
            payload: &[],
            default,
            wrap: false,
        });
    }
    Err(Error::InvalidFormat("missing worksheet data boundary"))
}

// BrtWsFmtInfo stores the maximum outline level, including after an ungroup.
fn outline_max(data: &mut [u8], limits: Limits, target: crate::raw::Kind) -> Result<()> {
    let column = target == kind::COL_INFO;
    let mut at = None;
    let mut level = 0;
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        if record.kind() == kind::WS_FMT_INFO && record.len() >= 12 {
            at = Some(records.offset() - record.len() + 10 + usize::from(column));
        } else if record.kind() == target {
            let flags = record
                .payload()
                .get(if column { 17 } else { 11 })
                .ok_or(Error::InvalidFormat("truncated outline flags"))?;
            level = level.max(flags & 7);
        } else if column && record.kind() == kind::BEGIN_SHEET_DATA {
            break;
        }
    }
    if let Some(at) = at {
        data[at] = level;
    }
    Ok(())
}

fn height(header: &mut [u8], value: Option<u16>, default: u16) -> Result<bool> {
    if value.is_some_and(|h| h > 8192) {
        return Err(Error::InvalidFormat("row height exceeds 8192 twips"));
    }
    let twips = value.unwrap_or(default).to_le_bytes();
    let changed = header[8..10] != twips || (header[11] & 32 != 0) != value.is_some();
    header[8..10].copy_from_slice(&twips);
    flag(&mut header[11], 32, Some(value.is_some()));
    Ok(changed)
}

fn width(info: &mut [u8; 18], value: Option<u16>, default: u16, missing: bool) -> bool {
    let units = u32::from(value.unwrap_or(default)).to_le_bytes();
    let resized = info[8..12] != units;
    let old = info[16];
    info[8..12].copy_from_slice(&units);
    if value.is_none() || missing || resized {
        flag(&mut info[16], 2, Some(value.is_some()));
    }
    if resized {
        info[16] &= !4;
    }
    resized || info[16] != old
}

fn emit(
    writer: &mut Encoder<&mut Vec<u8>>,
    mut info: [u8; 18],
    start: u32,
    end: u32,
) -> crate::raw::Result<()> {
    info[..4].copy_from_slice(&start.to_le_bytes());
    info[4..8].copy_from_slice(&end.to_le_bytes());
    writer.write_record(kind::COL_INFO, &info)
}

impl Edit {
    /// Change a row while keeping its cell spans and style intact.
    pub fn set_row_layout(&mut self, sheet: usize, row: Row, layout: &Layout) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let data = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let slot = row_slot(data, limits, row.get())?;
        let mut blank = [0; 17];
        let header = if slot.span.is_empty() {
            blank[..4].copy_from_slice(&row.get().to_le_bytes());
            blank[8..10].copy_from_slice(&slot.default.to_le_bytes());
            &blank[..]
        } else if slot.payload.len() < 17 {
            return Err(Error::InvalidFormat("truncated row header"));
        } else {
            slot.payload
        };
        let mut changed = header.to_vec();
        if let Some(size) = layout.size {
            height(&mut changed, size, slot.default)?;
        }
        flag(&mut changed[11], 16, layout.hidden);
        layout.group(&mut changed[11], 8)?;
        if changed != header {
            let visibility = (header[11] ^ changed[11]) & 16 != 0;
            let replacement = super::record_with_limits(kind::ROW_HDR, &changed, limits)?;
            let mut result = splice(data, slot.span, &replacement);
            if layout.outline.is_some() {
                outline_max(&mut result, limits, kind::ROW_HDR)?;
            }
            self.staged.replace_worksheet(&uri, result)?;
            if visibility {
                self.hidden.push((sheet, row.get()));
            }
        }
        Ok(())
    }

    /// Change one column. The original style and flags remain on both sides of a split span.
    pub fn set_column_layout(
        &mut self,
        sheet: usize,
        column: Column,
        layout: &Layout,
        best_fit: Option<bool>,
        number_format: Option<&str>,
    ) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let data = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let index = column.get();
        let normalized;
        let (data, slot) = match column_slot(data, limits, index)? {
            Some(slot) => (data, slot),
            None => {
                normalized = order::normalize(data, limits)?;
                let slot = column_slot(&normalized, limits, index)?
                    .ok_or(Error::InvalidFormat("overlapping normalized columns"))?;
                (normalized.as_slice(), slot)
            },
        };
        let mut original = [0; 18];
        original[8..12].copy_from_slice(&u32::from(slot.default).to_le_bytes());
        let (first, last) = if slot.span.is_empty() {
            (index, index)
        } else {
            original = slot
                .payload
                .try_into()
                .map_err(|_error| Error::InvalidFormat("invalid column info length"))?;
            (read_u32_le_at(&original, 0)?, read_u32_le_at(&original, 4)?)
        };
        let mut changed = original;
        if let Some(size) = layout.size {
            width(&mut changed, size, slot.default, slot.span.is_empty());
        }
        flag(&mut changed[16], 1, layout.hidden);
        flag(&mut changed[16], 4, best_fit);
        layout.group(&mut changed[17], 16)?;
        let mut staged = self.staged.clone();
        if let Some(code) = number_format {
            let styles = crate::conditional_formatting::edit::editable_styles(&mut staged)?;
            let mut bytes = staged.blob(&styles)?.to_vec();
            let xf = crate::cell_values::column_number_format(
                &mut bytes,
                read_u32_le_at(&original, 12)?,
                code,
                (
                    staged.opc(),
                    limits,
                    &crate::cell_values::ThemeFonts::default(),
                ),
            )?;
            changed[12..16].copy_from_slice(&xf.to_le_bytes());
            staged.replace_blob(&styles, bytes)?;
        }
        if changed == original {
            return Ok(());
        }
        let mut replacement = Vec::new();
        let mut writer = Encoder::new(&mut replacement, limits);
        if slot.wrap {
            writer.write_record(kind::BEGIN_COL_INFOS, &[])?;
        }
        if first < index {
            emit(&mut writer, original, first, index - 1)?;
        }
        emit(&mut writer, changed, index, index)?;
        if last > index {
            emit(&mut writer, original, index + 1, last)?;
        }
        if slot.wrap {
            writer.write_record(kind::END_COL_INFOS, &[])?;
        }
        let mut result = splice(data, slot.span, &replacement);
        if layout.outline.is_some() {
            outline_max(&mut result, limits, kind::COL_INFO)?;
        }
        staged.replace_worksheet(&uri, result)?;
        self.staged = staged;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn later_blocks_are_searched_before_inserting_columns() {
        let mut sheet = Vec::new();
        let mut writer = Encoder::new(&mut sheet, Limits::DEFAULT);
        for (first, last, width) in [(0u32, 1u32, 3000u32), (4, 5, 4000)] {
            writer.write_record(kind::BEGIN_COL_INFOS, &[]).unwrap();
            let mut info = [0; 18];
            info[..4].copy_from_slice(&first.to_le_bytes());
            info[4..8].copy_from_slice(&last.to_le_bytes());
            info[8..12].copy_from_slice(&width.to_le_bytes());
            writer.write_record(kind::COL_INFO, &info).unwrap();
            writer.write_record(kind::END_COL_INFOS, &[]).unwrap();
        }
        writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
        let later = column_slot(&sheet, Limits::DEFAULT, 4).unwrap().unwrap();
        assert_eq!(read_u32_le_at(later.payload, 8).unwrap(), 4000);
        let gap = column_slot(&sheet, Limits::DEFAULT, 2).unwrap().unwrap();
        assert_eq!(gap.span, later.span.start..later.span.start);
        assert!(!gap.wrap);
        let after = column_slot(&sheet, Limits::DEFAULT, 6).unwrap().unwrap();
        assert_eq!(after.span.start, later.span.end);
        let second = later.span.end - later.payload.len();
        sheet[second..second + 4].copy_from_slice(&0_u32.to_le_bytes());
        assert!(column_slot(&sheet, Limits::DEFAULT, 0).unwrap().is_none());
        let ordered = order::normalize(&sheet, Limits::DEFAULT).unwrap();
        for (index, width) in [(0, 3000), (1, 3000), (2, 4000), (5, 4000)] {
            let slot = column_slot(&ordered, Limits::DEFAULT, index)
                .unwrap()
                .unwrap();
            assert_eq!(read_u32_le_at(slot.payload, 8).unwrap(), width);
        }
    }

    #[test]
    fn row_insertion_precedes_the_next_rows_descent() {
        let mut sheet = Vec::new();
        let mut writer = Encoder::new(&mut sheet, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
        let before = writer.get_mut().len();
        writer
            .write_record(kind::AC_BEGIN, &[1, 0, 2, 14, 0, 128])
            .unwrap();
        writer.write_record(kind::RW_DESCENT, &[6, 0]).unwrap();
        writer.write_record(kind::AC_END, &[]).unwrap();
        let header = writer.get_mut().len();
        let mut row = [0; 17];
        row[0] = 5;
        writer.write_record(kind::ROW_HDR, &row).unwrap();
        assert_eq!(
            row_slot(&sheet, Limits::DEFAULT, 0).unwrap().span,
            before..before
        );
        assert_eq!(
            row_slot(&sheet, Limits::DEFAULT, 5).unwrap().span,
            header..sheet.len()
        );
    }
}
