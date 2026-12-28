//! An early check of the size of a semantic cell patch.

use super::{
    Change, MAX_PATCH_BYTES, ResourceChange, Result, Snapshot, StructuralChange, Value,
    change_is_effective,
};
use crate::error::{Error, LimitKind};
use litchi_core::patch::{JsonLimitKind, PatchError, PatchOperation};

/// Refuses changes whose texts alone fill more than one patch holds.
///
/// The JSON of a changed cell has the text before and after the change in
/// both directions, and a shared string has its text in both. The sum is a
/// lower bound of the patch size, so nothing that fits is refused here, and
/// an oversized patch is refused before its operations are built.
pub(super) fn check_texts(
    snapshot: &Snapshot,
    changes: &[Change],
    structural: &[StructuralChange],
    resources: &[ResourceChange],
) -> Result<()> {
    let fixed = changes
        .iter()
        .filter(|change| change_is_effective(snapshot, change))
        .map(|change| {
            let before = &snapshot.inner.sheets[change.sheet].entries[change.entry];
            text_len(&before.cell.value).saturating_add(text_len(&change.value))
        });
    let cells = structural.iter().map(|change| match change {
        StructuralChange::Cell { before, after, .. } => [before, after]
            .into_iter()
            .flatten()
            .map(|(_, value, _)| text_len(value))
            .fold(0, usize::saturating_add),
        _ => 0,
    });
    let strings = resources.iter().map(|change| match change {
        ResourceChange::SharedString { text, .. } => text.len(),
        _ => 0,
    });
    let bytes = fixed
        .chain(cells)
        .chain(strings)
        .fold(0, usize::saturating_add)
        .saturating_mul(2);
    if bytes > MAX_PATCH_BYTES {
        return Err(Error::Limit {
            kind: LimitKind::PatchBytes,
            observed: bytes as u64,
            maximum: MAX_PATCH_BYTES as u64,
        });
    }
    Ok(())
}

fn text_len(value: &Value) -> usize {
    match value {
        Value::Text(text) => text.len(),
        _ => 0,
    }
}

pub(super) fn inverse_error(error: PatchError, has_results: bool) -> Error {
    if has_results
        && matches!(
            error,
            PatchError::JsonLimit {
                kind: JsonLimitKind::OutputBytes | JsonLimitKind::PayloadBytes,
                ..
            }
        )
    {
        return Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "edit cells",
            "too many formula results change for one XLS undo patch. Move fewer lines or make this edit in Excel",
        );
    }
    super::patch_error(error)
}

// The JSON envelope has a smaller budget than the in-memory undo patch.
pub(super) fn export_error(error: PatchError, operations: &[PatchOperation]) -> Error {
    if matches!(
        error,
        PatchError::JsonLimit {
            kind: JsonLimitKind::OutputBytes,
            ..
        }
    ) && operations.iter().any(|op| {
        matches!(
            op.op.as_str(),
            "rows.insert" | "rows.delete" | "columns.insert" | "columns.delete"
        )
    }) {
        return Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "export XLS patch",
            "the XLS patch exceeds the JSON size limit. Apply it in memory or move fewer lines",
        );
    }
    super::patch_error(error)
}
