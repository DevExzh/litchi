//! A run can touch more slides than the source revision can retain.
use super::{
    Commit, Editable, Item, NativeEdit, Pptx, Result, commit_native,
    new_native_edit_with_snapshot_budget, stage_all,
};

pub(super) fn publish(
    base: &mut Pptx,
    source: Editable,
    mut edit: NativeEdit,
    items: &mut Vec<Item>,
    changes: &mut Vec<(usize, bool)>,
    budget: &mut usize,
) -> Result<(Pptx, Commit)> {
    let error = match stage_all(&mut edit, items, changes) {
        Ok(n) => return commit_native(base, source, edit, n),
        Err(e)
            if matches!(edit, NativeEdit::Source(_)) && super::super::capacity::slide_limit(&e) =>
        {
            e
        },
        Err(e) => return Err(e),
    };
    // The failing slide call was atomic. Publish only its predecessors
    // and keep their change reports. Failure diagnosis for the remaining
    // items must start from the very same revision and remaining budget.
    let Some(index) = error.item() else {
        return Err(error);
    };
    let cut = items.partition_point(|item| item.index < index);
    let prefix = if cut == 0 {
        drop(edit);
        None
    } else {
        let (after, commit) = commit_native(base, source, edit, cut)?;
        *budget = budget.saturating_sub(commit.snapshot_bytes());
        *base = after;
        items.drain(..cut);
        Some(commit)
    };
    *base = base.continue_eagerly(error)?;
    let owner = base.editable_owner()?;
    let mut edit = new_native_edit_with_snapshot_budget(base, &owner, *budget)?;
    let n = stage_all(&mut edit, items, changes)?;
    let (after, commit) = commit_native(base, owner, edit, n)?;
    Ok((
        after,
        match prefix {
            Some(first) => first.then(commit),
            None => commit,
        },
    ))
}
