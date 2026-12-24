use super::{
    DecodeError, HiddenStatesOwnerSnapshot, HiddenStatesSnapshot, RewriteDesired,
    RowOrColumnStateSnapshot, UuidSnapshot, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct UidIndexEntry {
    pub(super) uid: UuidSnapshot,
    pub(super) index: usize,
}

pub(super) fn uid_key(uid: UuidSnapshot) -> (u64, u64) {
    (uid.lower, uid.upper)
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct IndexRange {
    pub(super) start: usize,
    pub(super) len: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct ExtentIndexEntry {
    pub(super) uid: UuidSnapshot,
    range: IndexRange,
}

/// One sorted plan is prepared once and reused by both the sizing and emit
/// passes.  The flat storage keeps allocation count independent of graph
/// width: owner entries, every extent's row entries, and extent metadata are
/// each held in one bounded vector.
#[derive(Debug, Clone, Default)]
pub(super) struct RewriteIndexPlan {
    entries: Vec<UidIndexEntry>,
    extents: Vec<ExtentIndexEntry>,
    pub(super) owner_range: Option<IndexRange>,
}

impl RewriteIndexPlan {
    pub(super) fn extent_range(&self, uid: UuidSnapshot) -> Option<IndexRange> {
        self.extents
            .binary_search_by_key(&uid_key(uid), |entry| uid_key(entry.uid))
            .ok()
            .map(|index| self.extents[index].range)
    }

    fn entries(&self, range: IndexRange) -> Result<&[UidIndexEntry], DecodeError> {
        let end = range
            .start
            .checked_add(range.len)
            .ok_or_else(DecodeError::projection)?;
        self.entries
            .get(range.start..end)
            .ok_or_else(DecodeError::projection)
    }
}

fn append_hidden_state_index(
    entries: &mut Vec<UidIndexEntry>,
    states: &[HiddenStatesSnapshot],
) -> Result<IndexRange, DecodeError> {
    let start = entries.len();
    entries.extend(
        states
            .iter()
            .enumerate()
            .map(|(index, state)| UidIndexEntry {
                uid: state.hidden_states_uid,
                index,
            }),
    );
    let range = IndexRange {
        start,
        len: states.len(),
    };
    let slice = entries
        .get_mut(
            start
                ..start
                    .checked_add(range.len)
                    .ok_or_else(DecodeError::projection)?,
        )
        .ok_or_else(DecodeError::projection)?;
    slice.sort_unstable_by_key(|entry| uid_key(entry.uid));
    if slice
        .windows(2)
        .any(|window| window[0].uid == window[1].uid)
    {
        return Err(DecodeError::invalid("duplicate hidden-state UUID"));
    }
    Ok(range)
}

fn append_row_state_index(
    entries: &mut Vec<UidIndexEntry>,
    states: &[RowOrColumnStateSnapshot],
) -> Result<IndexRange, DecodeError> {
    let start = entries.len();
    entries.extend(
        states
            .iter()
            .enumerate()
            .map(|(index, state)| UidIndexEntry {
                uid: state.row_or_column_uid,
                index,
            }),
    );
    let range = IndexRange {
        start,
        len: states.len(),
    };
    let slice = entries
        .get_mut(
            start
                ..start
                    .checked_add(range.len)
                    .ok_or_else(DecodeError::projection)?,
        )
        .ok_or_else(DecodeError::projection)?;
    slice.sort_unstable_by_key(|entry| uid_key(entry.uid));
    if slice
        .windows(2)
        .any(|window| window[0].uid == window[1].uid)
    {
        return Err(DecodeError::invalid("duplicate row/column UUID"));
    }
    Ok(range)
}

fn index_counts(desired: &RewriteDesired) -> Result<(usize, usize), DecodeError> {
    let mut entries = 0usize;
    let mut extents = 0usize;
    let mut account_owner = |owner: &HiddenStatesOwnerSnapshot| -> Result<(), DecodeError> {
        entries = entries
            .checked_add(owner.hidden_states.len())
            .ok_or_else(DecodeError::projection)?;
        extents = extents
            .checked_add(
                owner
                    .hidden_states
                    .len()
                    .checked_mul(2)
                    .ok_or_else(DecodeError::projection)?,
            )
            .ok_or_else(DecodeError::projection)?;
        for hidden_states in &owner.hidden_states {
            entries = entries
                .checked_add(
                    hidden_states
                        .column_hidden_state_extent
                        .base_hidden_states
                        .len(),
                )
                .and_then(|value| {
                    value.checked_add(
                        hidden_states
                            .row_hidden_state_extent
                            .base_hidden_states
                            .len(),
                    )
                })
                .ok_or_else(DecodeError::projection)?;
        }
        Ok(())
    };
    match desired {
        RewriteDesired::TableInfo(_) | RewriteDesired::RowOrColumnState(_) => {},
        RewriteDesired::TableModel(value) => {
            if let Some(owner) = value.hidden_states_owner.as_ref() {
                account_owner(owner)?;
            }
        },
        RewriteDesired::HiddenStatesOwner(owner) => account_owner(owner)?,
        RewriteDesired::HiddenStateExtent(extent) => {
            entries = extent.base_hidden_states.len();
            extents = 1;
        },
    }
    Ok((entries, extents))
}

pub(super) fn build_rewrite_index_plan(
    desired: &RewriteDesired,
) -> Result<RewriteIndexPlan, DecodeError> {
    let (entry_count, extent_count) = index_counts(desired)?;
    let entry_bytes = entry_count
        .checked_mul(size_of::<UidIndexEntry>())
        .ok_or_else(DecodeError::projection)?;
    let extent_bytes = extent_count
        .checked_mul(size_of::<ExtentIndexEntry>())
        .ok_or_else(DecodeError::projection)?;
    let mut plan = RewriteIndexPlan::default();
    if entry_count != 0 {
        plan.entries
            .try_reserve_exact(entry_count)
            .map_err(|_| DecodeError::allocation(entry_bytes))?;
    }
    if extent_count != 0 {
        plan.extents
            .try_reserve_exact(extent_count)
            .map_err(|_| DecodeError::allocation(extent_bytes))?;
    }
    let mut add_owner = |owner: &HiddenStatesOwnerSnapshot| -> Result<(), DecodeError> {
        plan.owner_range = Some(append_hidden_state_index(
            &mut plan.entries,
            &owner.hidden_states,
        )?);
        for hidden_states in &owner.hidden_states {
            let column = append_row_state_index(
                &mut plan.entries,
                &hidden_states.column_hidden_state_extent.base_hidden_states,
            )?;
            plan.extents.push(ExtentIndexEntry {
                uid: hidden_states
                    .column_hidden_state_extent
                    .hidden_state_extent_uid,
                range: column,
            });
            let row = append_row_state_index(
                &mut plan.entries,
                &hidden_states.row_hidden_state_extent.base_hidden_states,
            )?;
            plan.extents.push(ExtentIndexEntry {
                uid: hidden_states
                    .row_hidden_state_extent
                    .hidden_state_extent_uid,
                range: row,
            });
        }
        Ok(())
    };
    match desired {
        RewriteDesired::TableModel(value) => {
            if let Some(owner) = value.hidden_states_owner.as_ref() {
                add_owner(owner)?;
            }
        },
        RewriteDesired::HiddenStatesOwner(owner) => add_owner(owner)?,
        RewriteDesired::HiddenStateExtent(extent) => {
            let range = append_row_state_index(&mut plan.entries, &extent.base_hidden_states)?;
            plan.extents.push(ExtentIndexEntry {
                uid: extent.hidden_state_extent_uid,
                range,
            });
        },
        RewriteDesired::TableInfo(_) | RewriteDesired::RowOrColumnState(_) => {},
    }
    plan.extents
        .sort_unstable_by_key(|entry| uid_key(entry.uid));
    if plan
        .extents
        .windows(2)
        .any(|window| window[0].uid == window[1].uid)
    {
        return Err(DecodeError::invalid("duplicate hidden-state extent UUID"));
    }
    Ok(plan)
}

pub(super) fn new_match_marks(plan: &RewriteIndexPlan) -> Result<Vec<u8>, DecodeError> {
    if plan.entries.is_empty() {
        return Ok(Vec::new());
    }
    let mut marks = Vec::new();
    marks
        .try_reserve_exact(plan.entries.len())
        .map_err(|_| DecodeError::allocation(plan.entries.len()))?;
    marks.resize(plan.entries.len(), 0);
    Ok(marks)
}

pub(super) fn find_uid_index(
    plan: &RewriteIndexPlan,
    range: IndexRange,
    expected: UuidSnapshot,
) -> Result<Option<usize>, DecodeError> {
    let entries = plan.entries(range)?;
    Ok(entries
        .binary_search_by_key(&uid_key(expected), |entry| uid_key(entry.uid))
        .ok()
        .map(|position| entries[position].index))
}

pub(super) fn mark_match(
    matched: &mut [u8],
    range: IndexRange,
    index: usize,
) -> Result<(), DecodeError> {
    let position = range
        .start
        .checked_add(index)
        .ok_or_else(DecodeError::projection)?;
    let mark = matched
        .get_mut(position)
        .ok_or_else(DecodeError::projection)?;
    // The emit pass measures each nested payload immediately before writing
    // it, so a desired record can be observed once by sizing and once by
    // emission. Source preflight has already rejected duplicate UUIDs; keep
    // this phase marker idempotent while retaining a single bitmap.
    *mark = 1;
    Ok(())
}

pub(super) fn is_matched(
    matched: &[u8],
    range: IndexRange,
    index: usize,
) -> Result<bool, DecodeError> {
    let position = range
        .start
        .checked_add(index)
        .ok_or_else(DecodeError::projection)?;
    matched
        .get(position)
        .map(|mark| *mark != 0)
        .ok_or_else(DecodeError::projection)
}
