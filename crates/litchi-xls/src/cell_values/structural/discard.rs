//! Drop only shared strings whose last reader was on the deleted tab.
//! Keep the producer's run data, extension bytes and Continue boundaries.

use super::{CONTINUE, EncodedSst, Error, Result, publish_strings};
use crate::cell_values::{SST, Snapshot};
use crate::records::SharedStringSstScan;

pub(in crate::cell_values) fn strings(
    source: &Snapshot,
    position: usize,
    workbook: &mut Vec<u8>,
) -> Result<()> {
    let Some(sheet) = source
        .inner
        .sheets
        .iter()
        .find(|s| s.workbook_index == position)
    else {
        return Ok(());
    };
    let mut indices = sheet.entries.iter().filter_map(|e| e.sst_index).peekable();
    if indices.peek().is_none() {
        return Ok(());
    }
    let count = source.inner.shared_strings.len();
    let mut retiring = vec![false; count];
    for i in indices {
        *retiring
            .get_mut(i as usize)
            .ok_or_else(|| Error::InvalidData("missing shared string".into()))? = true;
    }
    publish_strings(
        workbook,
        count,
        count,
        Vec::new(),
        None,
        None,
        &mut retiring,
    )
}

pub(super) fn compact(
    frames: &[litchi_biff::RecordRef<'_>],
    scan: &SharedStringSstScan,
    retiring: &[bool],
    out: &mut EncodedSst,
) -> Result<Vec<usize>> {
    let mut slots = vec![0; retiring.len()];
    let mut index = 0;
    let mut length = 0;
    for (frame, segment) in frames.iter().zip(&scan.segments) {
        let start = segment.logical_offset;
        let end = start + segment.len;
        let mut bytes = if start == 0 {
            crate::sheet_features::record(SST, &[0; 8])?
        } else {
            crate::sheet_features::record(CONTINUE, &[])?
        };
        while let Some(entry) = scan.entries.get(index) {
            if entry.start >= end {
                break;
            }
            if !retiring[index] {
                if entry.start >= start {
                    slots[index] = out.locations.len();
                    out.locations
                        .push((length + bytes.len(), bytes.len() as u16));
                }
                bytes.extend_from_slice(
                    &frame.payload()[entry.start.saturating_sub(start)..entry.end.min(end) - start],
                );
            }
            if entry.end > end {
                break;
            }
            index += 1;
        }
        if bytes.len() > 4 {
            let size = (bytes.len() - 4) as u16;
            bytes[2..4].copy_from_slice(&size.to_le_bytes());
            length += bytes.len();
            out.records.push(bytes);
        }
    }
    Ok(slots)
}
