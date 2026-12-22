//! Single row and column edits on the original worksheet stream.

use super::{Edit, Encoder, Error, Limits, Records, Result, kind};
use crate::part_edit::splice;
use litchi_core::binary::{read_u16_le_at, read_u32_le_at};
use litchi_sheet::{Column, Row};
use std::ops::Range;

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

// A missing dimension belongs before its next neighbour or the enclosing end record.
fn locate(data: &[u8], limits: Limits, target: crate::raw::Kind, index: u32) -> Result<Slot<'_>> {
    let column = target == kind::COL_INFO;
    let end = if column {
        kind::END_COL_INFOS
    } else {
        kind::END_SHEET_DATA
    };
    let mut default = if column { 8 * 256 } else { 300 };
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        let bytes = record.payload();
        let k = record.kind();
        if k == kind::WS_FMT_INFO {
            default = if !column {
                read_u16_le_at(bytes, 6)?
            } else {
                u16::try_from(read_u32_le_at(bytes, 0)?)
                    .unwrap_or(read_u16_le_at(bytes, 4)?.saturating_mul(256))
            };
        }
        let wrap = column && k == kind::BEGIN_SHEET_DATA;
        let found = if k == target {
            let first = read_u32_le_at(bytes, 0)?;
            let last = if column {
                read_u32_le_at(bytes, 4)?
            } else {
                first
            };
            if last < index {
                continue;
            }
            first <= index
        } else if wrap || k == end {
            false
        } else {
            continue;
        };
        let start = record.offset();
        return Ok(Slot {
            span: start..if found { records.offset() } else { start },
            payload: if found { bytes } else { &[] },
            default,
            wrap,
        });
    }
    Err(Error::InvalidFormat("missing worksheet dimension boundary"))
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

impl Edit {
    /// Change a row while keeping its cell spans and style intact.
    pub fn set_row_layout(&mut self, sheet: usize, row: Row, layout: &Layout) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let data = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let slot = locate(data, limits, kind::ROW_HDR, row.get())?;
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
        if let Some(height) = layout.size {
            if height.is_some_and(|h| h > 8192) {
                return Err(Error::InvalidFormat("row height exceeds 8192 twips"));
            }
            changed[8..10].copy_from_slice(&height.unwrap_or(slot.default).to_le_bytes());
            flag(&mut changed[11], 32, Some(height.is_some()));
        }
        flag(&mut changed[11], 16, layout.hidden);
        layout.group(&mut changed[11], 8)?;
        if changed != header {
            let replacement = super::record_with_limits(kind::ROW_HDR, &changed, limits)?;
            let mut result = splice(data, slot.span, &replacement);
            if layout.outline.is_some() {
                outline_max(&mut result, limits, kind::ROW_HDR)?;
            }
            self.staged.replace_worksheet(&uri, result)?;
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
        let slot = locate(data, limits, kind::COL_INFO, index)?;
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
        if let Some(width) = layout.size {
            changed[8..12].copy_from_slice(&u32::from(width.unwrap_or(slot.default)).to_le_bytes());
            flag(&mut changed[16], 2, Some(width.is_some()));
        }
        flag(&mut changed[16], 1, layout.hidden);
        flag(&mut changed[16], 4, best_fit.or(layout.size.map(|_| false)));
        layout.group(&mut changed[17], 16)?;
        let mut staged = self.staged.clone();
        if let Some(code) = number_format {
            let format = crate::cell_values::Format {
                number_format: Some(code.to_owned()),
                ..Default::default()
            };
            format.validate()?;
            let styles = crate::conditional_formatting::edit::styles_part(staged.opc())?.ok_or(
                Error::InvalidFormat("column formatting needs a styles part"),
            )?;
            let mut bytes = staged.blob(&styles)?.to_vec();
            let xf = crate::cell_values::restyle(
                &mut bytes,
                read_u32_le_at(&original, 12)?,
                &format,
                limits,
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
        let mut emit = |mut info: [u8; 18], start: u32, end: u32| {
            info[..4].copy_from_slice(&start.to_le_bytes());
            info[4..8].copy_from_slice(&end.to_le_bytes());
            writer.write_record(kind::COL_INFO, &info)
        };
        if first < index {
            emit(original, first, index - 1)?;
        }
        emit(changed, index, index)?;
        if last > index {
            emit(original, index + 1, last)?;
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
