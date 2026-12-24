//! Merge explicit sizes into the worksheet in coordinate order. Equal
//! coordinates keep their command order, including changes back to the
//! original value and column splits left behind by those changes.

use super::{
    Column, Edit, Encoder, Error, Limits, Records, Result, Row, column_slot, height, kind,
    read_u32_le_at, row_slot, width,
};

/// One explicit row height or column width.
#[derive(Clone, Copy, Debug)]
#[non_exhaustive]
pub enum Resize {
    /// Height in twips.
    Row(Row, u16),
    /// Width in 256ths of a character.
    Column(Column, u16),
}

// Coordinate, input position and size. Sorting also orders repeated writes.
type Request = (u32, usize, u16);

impl Edit {
    /// Set sizes on one sheet, returning the change verdict for each request in order.
    ///
    /// # Errors
    /// Returns an error without staging the change if the worksheet, column
    /// spans, sizes or binary index cannot be edited together.
    pub fn set_sizes(&mut self, sheet: usize, sizes: &[Resize]) -> Result<Vec<bool>> {
        let uri = self.staged.worksheet(sheet)?;
        let data = self.staged.blob(&uri)?;
        let limits = self.staged.raw_limits();
        let mut rows = Vec::new();
        let mut cols = Vec::new();
        for (at, &size) in sizes.iter().enumerate() {
            match size {
                Resize::Row(row, value) => rows.push((row.get(), at, value)),
                Resize::Column(col, value) => cols.push((col.get(), at, value)),
            }
        }
        rows.sort_unstable();
        cols.sort_unstable();
        let mut changed = vec![false; sizes.len()];
        let mut output = Vec::with_capacity(data.len());
        let normalized;
        let (data, mut cursor) = if cols.is_empty() {
            (data, 0)
        } else {
            let (source, tail) = match column_slot(data, limits, u32::MAX)? {
                Some(tail) => (data, tail),
                None => {
                    normalized = super::order::normalize(data, limits)?;
                    let tail = column_slot(&normalized, limits, u32::MAX)?
                        .ok_or(Error::InvalidFormat("overlapping normalized columns"))?;
                    (normalized.as_slice(), tail)
                },
            };
            let cursor = columns(source, limits, tail, &cols, &mut output, &mut changed)?;
            // An unchanged width must leave even an unordered column block
            // alone when a row height in the same group changes.
            if changed.contains(&true) {
                (source, cursor)
            } else {
                output.clear();
                (data, 0)
            }
        };
        for group in rows.chunk_by(|a, b| a.0 == b.0) {
            let row = group[0].0;
            // Keep the original row prefixes and spans. An explicit height
            // never needs the default from the already consumed prefix.
            let slot = row_slot(&data[cursor..], limits, row)?;
            let mut header = if slot.span.is_empty() {
                let mut blank = vec![0; 17];
                blank[..4].copy_from_slice(&row.to_le_bytes());
                blank
            } else if slot.payload.len() < 17 {
                return Err(Error::InvalidFormat("truncated row header"));
            } else {
                slot.payload.to_vec()
            };
            for &(_, at, value) in group {
                changed[at] = height(&mut header, Some(value), slot.default)?;
            }
            if group.iter().any(|&(_, at, _)| changed[at]) {
                output.extend_from_slice(&data[cursor..cursor + slot.span.start]);
                Encoder::new(&mut output, limits).write_record(kind::ROW_HDR, &header)?;
            } else {
                output.extend_from_slice(&data[cursor..cursor + slot.span.end]);
            }
            cursor += slot.span.end;
        }
        if changed.contains(&true) {
            output.extend_from_slice(&data[cursor..]);
            self.staged.replace_worksheet(&uri, output)?;
        }
        Ok(changed)
    }
}

fn columns(
    data: &[u8],
    limits: Limits,
    tail: super::Slot<'_>,
    cols: &[Request],
    output: &mut Vec<u8>,
    changed: &mut [bool],
) -> Result<usize> {
    // Use the normal insertion point after the final column block. A gap
    // between blocks belongs to the block of the next higher column.
    let mut cursor = 0;
    let mut groups = cols.chunk_by(|a, b| a.0 == b.0).peekable();
    let mut records = Records::new(data, limits);
    while let Some(record) = records.next() {
        let record = record?;
        let last_slot = record.kind() == kind::BEGIN_SHEET_DATA;
        let (start, first, last) = if last_slot {
            (tail.span.start, u32::MAX, u32::MAX)
        } else if record.kind() == kind::COL_INFO {
            let first = read_u32_le_at(record.payload(), 0)?;
            let last = read_u32_le_at(record.payload(), 4)?;
            if first > last
                || last > Column::LAST.get()
                || record.offset() >= tail.span.start
                || tail.wrap
            {
                return Err(Error::InvalidFormat(
                    "cannot resize overlapping or unbounded columns together",
                ));
            }
            (record.offset(), first, last)
        } else {
            continue;
        };
        let Some(next) = groups.peek() else { break };
        if next[0].0 > last {
            continue;
        }
        let original = if last_slot {
            [0; 18]
        } else {
            record
                .payload()
                .try_into()
                .map_err(|_error| Error::InvalidFormat("invalid column info length"))?
        };
        output.extend_from_slice(&data[cursor..start]);
        cursor = start;
        let mut writer = Encoder::new(&mut *output, limits);
        if tail.wrap {
            writer.write_record(kind::BEGIN_COL_INFOS, &[])?;
        }
        let mut left = first;
        while let Some(group) = groups.next_if(|group| group[0].0 <= last) {
            let index = group[0].0;
            let mut missing = index < first;
            let mut info = if missing { [0; 18] } else { original };
            for &(_, at, value) in group {
                changed[at] = width(&mut info, Some(value), tail.default, missing);
                missing = false;
            }
            if !group.iter().any(|&(_, at, _)| changed[at]) {
                continue;
            }
            if left < index {
                super::emit(&mut writer, original, left, index - 1)?;
            }
            super::emit(&mut writer, info, index, index)?;
            if index >= first {
                left = index + 1;
                cursor = records.offset();
            }
        }
        if left > first && left <= last {
            super::emit(&mut writer, original, left, last)?;
        }
        if tail.wrap {
            writer.write_record(kind::END_COL_INFOS, &[])?;
        }
        if last_slot {
            break;
        }
    }
    Ok(cursor)
}
