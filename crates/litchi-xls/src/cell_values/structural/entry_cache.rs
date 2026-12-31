//! Excel's cache of formula cells (`EntExU2`) beside what-if tables.
//!
//! Excel refuses to open a worksheet whose cache lists a cell inside the
//! results of a what-if table. The cached row is moved out of the grid rows
//! in use while a table covers it and moved back when the table leaves, so an
//! edit and its inverse restore the same bytes.
use super::{RawRecord, Result, RowData, TABLE, raw_records};
use litchi_core::binary::read_u16_le_at;
use std::collections::BTreeMap;

const ENT_EX_U2: u16 = 0x01c2;
/// Excel does not document the entries. In the files it wrote, bytes 2 and 3
/// are the row and byte 8 is the column of a formula cell.
const ENTRY: usize = 12;
const PARKED: u16 = 0x8000;

type Area = [u16; 4];

/// The result ranges before and after an edit of a worksheet with a cache.
#[derive(Default)]
pub(super) struct Tables {
    before: Vec<Area>,
    after: Vec<Area>,
}

fn area(bytes: &[u8]) -> Result<Option<Area>> {
    if read_u16_le_at(bytes, 0)? != TABLE || bytes.len() < 10 {
        return Ok(None);
    }
    Ok(Some([
        read_u16_le_at(bytes, 4)?,
        read_u16_le_at(bytes, 6)?,
        bytes[8].into(),
        bytes[9].into(),
    ]))
}

fn covers(tables: &[Area], row: u16, column: u16) -> bool {
    tables
        .iter()
        .any(|t| (t[0]..=t[1]).contains(&row) && (t[2]..=t[3]).contains(&column))
}

impl Tables {
    pub(super) fn new(
        worksheet: &[u8],
        records: &[RawRecord],
        rows: &BTreeMap<u16, RowData>,
    ) -> Result<Self> {
        let mut tables = Self::default();
        if records.iter().rev().any(|r| r.kind == ENT_EX_U2) {
            for record in records.iter().filter(|r| r.kind == TABLE) {
                tables
                    .before
                    .extend(area(&worksheet[record.start..record.end])?);
            }
            for bytes in rows.values().flat_map(|row| &row.cell_records) {
                tables.after.extend(area(bytes)?);
            }
        }
        Ok(tables)
    }

    /// Park the cached cells that a table covers now and restore the cells
    /// that only an earlier table covered.
    pub(super) fn settle(&self, tail: &mut [u8]) -> Result<()> {
        if self.before.is_empty() && self.after.is_empty() {
            return Ok(());
        }
        for record in raw_records(tail)? {
            if record.kind != ENT_EX_U2 {
                continue;
            }
            for entry in tail[record.start + 4..record.end].chunks_exact_mut(ENTRY) {
                let mut row = read_u16_le_at(entry, 2)?;
                let column = u16::from(entry[8]);
                if row & PARKED != 0 && covers(&self.before, row ^ PARKED, column) {
                    row ^= PARKED;
                }
                if covers(&self.after, row, column) {
                    row ^= PARKED;
                }
                entry[2..4].copy_from_slice(&row.to_le_bytes());
            }
        }
        Ok(())
    }
}
