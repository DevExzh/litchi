//! Move PtgExp pointers together. Only the old and new owners need
//! individual undo entries even for a shared formula filling a column.
use super::*;
use crate::cell_values::{Snapshot, groups, record_group};

pub(super) fn retarget(
    sheet: &mut [u8],
    source: &Snapshot,
    changes: &[&StructuralChange],
) -> Result<()> {
    let mut moved = BTreeMap::new();
    for change in changes {
        if let StructuralChange::Cell {
            sheet,
            reference,
            before: Some((Storage::Formula, ..)),
            records: Some(raw),
            ..
        } = change
            && let Some((SHARED_FORMULA, to)) = groups::pointer(raw)
            && let Some((SHARED_FORMULA, from)) =
                groups::pointer(record_group::source(source, *sheet, *reference)?)
            && from != to
            && (*reference == to || *reference == from)
        {
            moved.insert(from, to);
        }
    }
    if !moved.is_empty() {
        for (_, rec) in top_level(&raw_records(sheet)?) {
            if rec.kind == FORMULA
                && let Some((SHARED_FORMULA, old)) = groups::pointer(&sheet[rec.start..rec.end])
                && let Some(new) = moved.get(&old)
            {
                sheet[rec.start + 27..rec.start + 29].copy_from_slice(&new.row.to_le_bytes());
                sheet[rec.start + 29] = new.column;
            }
        }
    }
    Ok(())
}
