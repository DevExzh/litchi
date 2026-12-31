//! Invalidate only a worksheet formula cache that overlaps what-if results.

use super::{RawRecord, TABLE};

pub(super) const ENT_EX_U2: u16 = 0x01c2;

/// Excel rejects a cached formula cell inside a Table. EntExU2 is disposable
/// ([MS-XLS] 2.4.102). In Excel's 12-byte entries the row starts at byte 2
/// and the column at byte 8. There is no safe substitute row in the grid.
pub(super) fn discard(sheet: &mut Vec<u8>, records: &[RawRecord]) {
    for (i, cache) in records.iter().enumerate().rev() {
        if cache.kind != ENT_EX_U2 {
            continue;
        }
        let entries = &sheet[cache.start + 4..cache.end];
        // The worksheet cache follows the cell table. Use its final positions,
        // including tables moved by a shift, before relocating later sheets.
        if records[..i].iter().any(|r| {
            if r.kind != TABLE || r.end - r.start < 10 {
                return false;
            }
            let Ok(area) = crate::cell_values::groups::range(&sheet[r.start..r.end]) else {
                return false;
            };
            entries.chunks_exact(12).any(|entry| {
                area.contains(super::Reference {
                    row: u16::from_le_bytes([entry[2], entry[3]]),
                    column: entry[8],
                })
            })
        }) {
            sheet.drain(cache.start..cache.end);
        }
    }
}
