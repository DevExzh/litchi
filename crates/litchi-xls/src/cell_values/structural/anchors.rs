//! Move PtgExp pointers together. Only the old and new owners need
//! individual undo entries even for a shared formula filling a column.
use super::*;
use crate::cell_values::{Snapshot, groups, record_group};

pub(super) enum Cells<'a> {
    Rows(&'a mut BTreeMap<u16, RowData>),
    Rowless(&'a mut [u8]),
}

pub(super) fn retarget(
    cells: Cells<'_>,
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
    if moved.is_empty() {
        return Ok(());
    }
    let update = |raw: &mut [u8]| {
        if let Some((SHARED_FORMULA, old)) = groups::pointer(raw)
            && let Some(new) = moved.get(&old)
        {
            raw[27..29].copy_from_slice(&new.row.to_le_bytes());
            raw[29] = new.column;
        }
    };
    match cells {
        Cells::Rows(rows) => {
            for record in rows.values_mut().flat_map(|row| &mut row.cell_records) {
                if record_kind(record)? == FORMULA {
                    update(record);
                }
            }
        },
        Cells::Rowless(sheet) => {
            for (_, rec) in top_level(&raw_records(sheet)?) {
                if rec.kind == FORMULA {
                    update(&mut sheet[rec.start..rec.end]);
                }
            }
        },
    }
    Ok(())
}
