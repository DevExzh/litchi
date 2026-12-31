//! Stage independent cell formats in one native worksheet edit.
use super::{
    CELL_WRITE_TABLE, CellSetter, Commit, PreparedCells, SemanticLimits, Xlsx,
    edit_with_snapshot_limit,
};
use crate::BatchItem;
use crate::batch::BatchOp;
use crate::format::xlsx::BatchWrite;
use std::collections::HashMap;

pub(crate) fn only(props: &crate::Props<'_>) -> bool {
    use crate::registry::Access;
    use CellSetter::{Clear, Formula, Ref, Runs, Type, Value};
    props.iter().all(|(key, value)| {
        !matches!(value, crate::PropValue::List(_))
            && CELL_WRITE_TABLE.lookup(key.as_str()).is_some_and(|(_, entry)| {
                matches!(entry.access, Access::SetAndAdd(setter) if !matches!(setter, Value | Formula | Clear | Type | Runs | Ref))
            })
    })
}

pub(crate) fn batch(
    file: &Xlsx,
    items: &[BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<BatchWrite> {
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    let owner = file.adopt_workbook(source.clone());
    let mut edit = edit_with_snapshot_limit(&source, budget).ok()?;
    let mut order = HashMap::new();
    let mut sheet = None;
    let mut remaining = limits.max_staged_bytes();
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let BatchOp::Set { target, props } = BatchOp::try_from(item).ok()? else {
            return None;
        };
        let [_, step] = target.path()?.path().steps() else {
            return None;
        };
        step.cell_ref()?;
        let cells = PreparedCells::new(&owner, &target, &props, limits, Some(&source)).ok()?;
        let [cell] = cells.targets.as_slice() else {
            return None;
        };
        // A second command at this address must see the first one's XF.
        if cells.operation.payload.is_some()
            || sheet.replace(cell.sheet).is_some_and(|s| s != cell.sheet)
            || order.insert(cell.address, i).is_some()
        {
            return None;
        }
        remaining = remaining.checked_sub(cells.staged_bytes())?;
        cells.apply(&owner, &mut edit).ok()?;
    }
    *at = items.len();
    let native = edit.commit_with_style_order(&order).ok()?;
    // The native resolver drops properties that already match the source.
    let mut results = vec![(false, None); items.len()];
    for change in native.patch().changes() {
        if let Some((address, ..)) = change.cell() {
            results[*order.get(&address)?].0 = true;
        }
    }
    let commit = Commit::from_native_with_limit(file, source, native, budget).ok()?;
    Some((commit, results, Vec::new()))
}
