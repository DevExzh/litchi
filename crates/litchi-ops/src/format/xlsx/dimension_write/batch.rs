//! Publish compatible worksheet layout commands together.

use super::{
    Commit, DimensionKind, HashSet, SemanticLimits, Xlsx, admit_rows, apply_rows, check_target_count,
    edit_with_snapshot_limit, resolve_targets, row_charge,
};
use crate::format::xlsx::BatchWrite;

/// Publish distinct row assignments before their cells. The cell writer
/// expands an empty row by moving its coordinate after its attributes.
/// Keeping these two edits separate preserves that spelling on replay.
pub(crate) fn row_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<BatchWrite> {
    use crate::batch::BatchOp;
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    let mut edit = edit_with_snapshot_limit(&source, budget).ok()?;
    let owner = file.adopt_workbook(source.clone());
    let mut rows = std::collections::HashMap::new();
    let mut cells = Vec::new();
    let mut populated = HashSet::new();
    let mut results = vec![(false, None); items.len()];
    let mut sheet = None;
    let mut staged = 0usize;
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let BatchOp::Set { target, props } = BatchOp::try_from(item).ok()? else {
            return None;
        };
        let path = target.path()?;
        let [_, step] = path.path().steps() else {
            return None;
        };
        if let Some(at) = step.cell_ref() {
            populated.insert(at.row());
            cells.push(i);
            continue;
        }
        let resolved = resolve_targets(&owner, &target, limits).ok()??;
        if resolved.kind != DimensionKind::Row
            || rows.len() + resolved.targets.len() > limits.max_expanded_targets()
        {
            return None;
        }
        for row in &resolved.targets {
            if sheet.replace(row.sheet).is_some_and(|s| s != row.sheet)
                || populated.contains(&row.index)
                || rows.insert(row.index, i).is_some()
            {
                return None;
            }
        }
        let assignments = admit_rows(&props).ok()?;
        staged = staged.checked_add(
            row_charge(&assignments, limits)
                .ok()?
                .checked_mul(resolved.targets.len())?,
        )?;
        check_target_count(1, staged, limits).ok()?;
        apply_rows(&mut edit, &resolved.targets, &assignments).ok()?;
    }
    *at = items.len();
    let native = edit.commit().ok()?;
    for change in native.patch().changes() {
        if let Some((row, ..)) = change.row() {
            results[*rows.get(&row.get())?].0 = true;
        }
    }
    let commit = Commit::from_native_with_limit(file, source, native, budget).ok()?;
    Some((commit, results, cells))
}
