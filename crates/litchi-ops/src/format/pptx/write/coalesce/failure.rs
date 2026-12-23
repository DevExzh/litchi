//! Recover the first failing wire item after a native shape run is refused.
use super::{
    Editable, Item, NativeEdit, Pptx, native_error, new_native_edit_with_snapshot_budget, stage_one,
};
use crate::{Code, Error, Result};

fn replay_prefix(
    base: &Pptx,
    source: &Editable,
    items: &[Item],
    remaining_snapshot: usize,
) -> Result<()> {
    let mut edit = new_native_edit_with_snapshot_budget(base, source, remaining_snapshot)?;
    for item in items {
        stage_one(&mut edit, &item.plan).map_err(|error| error.with_item(item.index))?;
    }
    match edit {
        NativeEdit::Source(edit) => edit.commit().map_err(native_error).map(|_| ()),
        NativeEdit::Eager(edit) => edit.commit().map_err(native_error).map(|_| ()),
    }
}

pub(super) fn locate_failure(
    base: &Pptx,
    items: &[Item],
    error: Error,
    remaining_snapshot: usize,
) -> Error {
    let Some(first) = items.first() else {
        return error;
    };
    if matches!(
        error.code(),
        Code::IoError | Code::Cancelled | Code::InternalError | Code::DocumentProtected
    ) {
        return error.with_item(first.index);
    }
    let source = match if base.signature() == crate::format::signature::Signature::Signed {
        base.editable_owner_for_write()
    } else {
        base.editable_owner()
    } {
        Ok(source) => source,
        Err(error) => return error.with_item(first.index),
    };
    // Usually failure occurred while staging a particular native item.
    // Replay once in wire order to recover that exact index, rather than
    // replaying every prefix (quadratic native calls on a late failure).
    let mut failure = match replay_prefix(base, &source, items, remaining_snapshot) {
        Ok(()) => return error.with_item(first.index),
        Err(failure) if failure.item().is_some() => return failure,
        Err(failure) => failure,
    };
    // Only commit-level failures need prefix isolation. Distinct targets
    // preserve shape topology; staging errors above already carry an index.
    let mut low = 1;
    let mut high = items.len();
    while low < high {
        let middle = low + (high - low) / 2;
        match replay_prefix(base, &source, &items[..middle], remaining_snapshot) {
            Ok(()) => low = middle + 1,
            Err(error) if error.item().is_some() => return error,
            Err(error) => {
                failure = error;
                high = middle;
            },
        }
    }
    failure.with_item(items[low - 1].index)
}
