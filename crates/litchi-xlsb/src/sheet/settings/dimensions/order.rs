//! Recover worksheet column spans that are out of order or overlap.

use super::{Encoder, Error, Limits, Records, Result, kind, read_u32_le_at};
use litchi_sheet::COLUMNS;

// A filled column points to the next candidate. Compress the path so
// repeatedly overlapping records do not repeatedly visit a wide span.
fn available(next: &mut [usize], mut at: usize) -> usize {
    while next[at] != at {
        next[at] = next[next[at]];
        at = next[at];
    }
    at
}

#[cold]
pub(super) fn normalize(data: &[u8], limits: Limits) -> Result<Vec<u8>> {
    let mut next: Vec<_> = (0..=COLUMNS as usize).collect();
    let mut owners = vec![None; COLUMNS as usize];
    let mut last_slot = 0;
    // The XLSB reader uses the first span containing a column.
    for record in Records::new(data, limits) {
        let record = record?;
        if record.kind() == kind::BEGIN_SHEET_DATA {
            break;
        }
        if record.kind() == kind::COL_INFO {
            let info: &[u8; 18] = record
                .payload()
                .try_into()
                .map_err(|_length| Error::InvalidFormat("invalid column info length"))?;
            let first = read_u32_le_at(info, 0)?;
            let last = read_u32_le_at(info, 4)?;
            if first > last || last >= COLUMNS {
                return Err(Error::InvalidFormat("invalid column range"));
            }
            let mut i = available(&mut next, first as usize);
            while i <= last as usize {
                owners[i] = Some(info);
                next[i] = available(&mut next, i + 1);
                i = next[i];
            }
            last_slot = record.offset();
        }
    }

    // Reuse slots across multiple column blocks. Only the last one needs
    // to accommodate additional pieces when an earlier span cuts a hole.
    let mut out = Vec::with_capacity(data.len());
    let mut records = Records::new(data, limits);
    let mut start = 0;
    let mut block = None;
    let mut cursor = 0;
    while let Some(record) = records.next() {
        let record = record?;
        let at = record.offset();
        match record.kind() {
            kind::BEGIN_SHEET_DATA => break,
            kind::BEGIN_COL_INFOS => {
                out.extend_from_slice(&data[cursor..records.offset()]);
                cursor = records.offset();
                block = Some((out.len(), records.offset() - at));
            },
            kind::END_COL_INFOS => {
                // Preserve other records even in an otherwise redundant block.
                if let Some((end, len)) = block.take()
                    && out.len() == end
                    && cursor == at
                {
                    out.truncate(end - len);
                    cursor = records.offset();
                }
            },
            kind::COL_INFO => {
                out.extend_from_slice(&data[cursor..at]);
                cursor = records.offset();
                let mut writer = Encoder::new(&mut out, limits);
                while start < owners.len() {
                    let Some(info) = owners[start] else {
                        start += 1;
                        continue;
                    };
                    let mut end = start + 1;
                    while owners.get(end) == Some(&Some(info)) {
                        end += 1;
                    }
                    let mut payload = *info;
                    payload[..4].copy_from_slice(&(start as u32).to_le_bytes());
                    payload[4..8].copy_from_slice(&((end - 1) as u32).to_le_bytes());
                    writer.write_record(kind::COL_INFO, &payload)?;
                    start = end;
                    if at != last_slot {
                        break;
                    }
                }
            },
            _ => {},
        }
    }
    out.extend_from_slice(&data[cursor..]);
    Ok(out)
}
