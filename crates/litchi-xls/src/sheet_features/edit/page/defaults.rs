//! Worksheet size overrides. DefaultRowHeight precedes WsBool, but Excel
//! writes the fractional column width after the window and custom views.

use super::{Error, PageChange, RefusalKind, Result, invalid, stream, unique};
use crate::cell_values::STANDARD_WIDTH;
use crate::worksheet::layout::DEFAULT_ROW_HEIGHT_RECORD_TYPE as ROW_HEIGHT;

pub(super) fn blocked(key: &'static str, reason: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        RefusalKind::UnsupportedProperty,
        key,
        reason,
    ))
}

pub(super) fn apply(
    bytes: &mut [u8],
    layout: &stream::Sheet,
    change: &PageChange,
    changes: &mut Vec<(usize, usize, Vec<u8>)>,
) -> Result<()> {
    let records = &layout.records;
    if let Some(height) = change.default_row_height {
        if !(1..=8179).contains(&height) {
            return Err(invalid("default row height must be 1 through 8179 twips"));
        }
        let malformed = || {
            blocked(
                "defaultRowHeight",
                "repair the ambiguous DefaultRowHeight record in Excel before changing the default height",
            )
        };
        let head = &records[..layout.dimensions];
        if let Some(old) = unique(head, ROW_HEIGHT).map_err(|_| malformed())? {
            if old.payload(bytes).len() != 4 {
                return Err(malformed());
            }
            // fUnsynced is independent of hidden rows and thick borders.
            if bytes[old.start + 6..old.end] != height.to_le_bytes() {
                bytes[old.start + 4] |= 1;
                bytes[old.start + 6..old.end].copy_from_slice(&height.to_le_bytes());
            }
        } else {
            let at = head
                .iter()
                .find(|r| r.kind == stream::WS_BOOL)
                .ok_or_else(malformed)?
                .start;
            let [lo, hi] = height.to_le_bytes();
            changes.push((at, at, stream::record(ROW_HEIGHT, &[1, 0, lo, hi])?));
        }
    }
    if let Some(width) = change.default_column_width {
        if !(1..=255 * 256).contains(&width) {
            return Err(invalid(
                "default column width must be positive and at most 255 characters",
            ));
        }
        let malformed = || {
            blocked(
                "defaultColWidth",
                "repair the ambiguous DxGCol record in Excel before changing the default width",
            )
        };
        if let Some(old) =
            unique(&records[layout.cells_end..], STANDARD_WIDTH).map_err(|_| malformed())?
        {
            if old.payload(bytes).len() != 2 {
                return Err(malformed());
            }
            bytes[old.start + 4..old.end].copy_from_slice(&width.to_le_bytes());
        } else {
            let at = records[layout.before_rank(9, &[])].start;
            changes.push((
                at,
                at,
                stream::record(STANDARD_WIDTH, &width.to_le_bytes())?,
            ));
        }
    }
    Ok(())
}
