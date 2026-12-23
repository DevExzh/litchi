//! Outline maxima in the worksheet header after a layout edit.

use super::{COL_INFO, DEF_COL_WIDTH, DIMENSIONS, EOF, ROW, adjust_worksheet_index_offsets};
use crate::{Error, Result};
use litchi_biff::Records;
use litchi_core::binary;

/// [MS-XLS] 2.4.134 Guts stores zero for no outline or the maximum
/// level plus one. Recompute from the final rows and split column spans
/// so lowering the last maximum works as well as raising it.
pub(super) fn sync_guts(sheet: &mut Vec<u8>) -> Result<()> {
    const GUTS: u16 = 0x0080;
    let mut rows = 0;
    let mut columns = 0;
    let mut guts = None;
    let mut insert = None;
    let mut depth = 0_usize;
    for item in Records::new(sheet, litchi_biff::Limits::default())? {
        let record = item?;
        let data = record.payload();
        match record.kind().get() {
            0x0809 => depth += 1,
            EOF if depth <= 1 => break,
            EOF => depth -= 1,
            _ if depth != 1 => continue,
            ROW => rows = rows.max(binary::read_u16_le_at(data, 12)? & 7),
            COL_INFO => columns = columns.max((binary::read_u16_le_at(data, 8)? >> 8) & 7),
            GUTS => {
                if data.len() != 8 || guts.replace(record.offset()).is_some() {
                    return Err(Error::InvalidData(
                        "invalid or duplicate worksheet Guts".into(),
                    ));
                }
            },
            0x0225 | 0x0081 | DEF_COL_WIDTH | DIMENSIONS => {
                insert.get_or_insert(record.offset());
            },
            _ => {},
        }
    }
    let start = if let Some(start) = guts {
        start
    } else {
        if rows == 0 && columns == 0 {
            return Ok(());
        }
        let at = insert.ok_or(Error::Internal("worksheet has no Guts insertion point"))?;
        sheet.splice(at..at, [0x80, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        adjust_worksheet_index_offsets(sheet, 0, 12)?;
        at
    };
    for (offset, level) in [(8, rows), (10, columns)] {
        let count = if level == 0 { 0 } else { level + 1 };
        sheet[start + offset..start + offset + 2].copy_from_slice(&count.to_le_bytes());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::super::{DBCELL, INDEX, tests::raw_record};
    use super::*;

    #[test]
    fn missing_gutters_are_inserted_before_default_height_and_relocate_index() {
        let mut bytes = raw_record(0x0809, &[0; 16]);
        let mut index = [0; 20];
        index[12..16].copy_from_slice(&152_u32.to_le_bytes());
        index[16..20].copy_from_slice(&196_u32.to_le_bytes());
        bytes.extend(raw_record(INDEX, &index));
        bytes.extend(raw_record(0x0225, &[0, 0, 255, 0]));
        bytes.extend(raw_record(DEF_COL_WIDTH, &[8, 0]));
        bytes.extend(raw_record(DIMENSIONS, &[0; 14]));
        let mut row = [0; 16];
        row[12] = 0x13;
        bytes.extend(raw_record(ROW, &row));
        bytes.extend(raw_record(DBCELL, &[0; 4]));
        bytes.extend(raw_record(EOF, &[]));
        sync_guts(&mut bytes).unwrap();
        assert_eq!(
            &bytes[44..56],
            raw_record(0x0080, &[0, 0, 0, 0, 4, 0, 0, 0])
        );
        assert_eq!(binary::read_u32_le_at(&bytes, 36).unwrap(), 164);
        assert_eq!(binary::read_u32_le_at(&bytes, 40).unwrap(), 208);
    }
}
