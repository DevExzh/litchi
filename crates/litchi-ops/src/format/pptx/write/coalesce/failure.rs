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
    let replay = |count| replay_prefix(base, &source, &items[..count], remaining_snapshot);
    let mut high = items.len();
    let Err(mut failure) = replay(high) else {
        return error.with_item(first.index);
    };
    if let Some(index) = failure.item() {
        // A staging refusal can mask an earlier commit refusal. Rebuild just
        // the successful stages in a fresh edit, without the failed mutation.
        // Reapplied values leave gaps in the wire indices.
        high = items.partition_point(|item| item.index < index);
        if high == 0 {
            return failure;
        }
        let Err(earlier) = replay(high) else {
            return failure;
        };
        failure = earlier;
    }
    // Only a failing prefix needs bisection. The lower bound starts at
    // one because the empty edit cannot be responsible for a wire error.
    let mut low = 1;
    while low < high {
        let middle = low + (high - low) / 2;
        match replay(middle) {
            Ok(()) => low = middle + 1,
            Err(error) => {
                failure = error;
                high = middle;
            },
        }
    }
    failure.with_item(items[low - 1].index)
}
