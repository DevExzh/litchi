use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, HiddenStateExtentSnapshot,
    HiddenStatesOwnerSnapshot, HiddenStatesSnapshot, MAX_CONSTRUCTED_STATES, ParsedHiddenStates,
    ParsedState, RowOrColumnStateSnapshot, UuidSnapshot, size_of, uid_key,
};

pub(super) fn reserve_states<T>(
    states: &mut Vec<T>,
    count: usize,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let maximum = options.max_states.min(MAX_CONSTRUCTED_STATES);
    if count > maximum {
        return Err(DecodeError::limit(DecodeLimit::States {
            observed: count,
            maximum,
        }));
    }
    if count == 0 {
        return Ok(());
    }
    let bytes = count
        .checked_mul(size_of::<T>())
        .ok_or_else(DecodeError::projection)?;
    budget.allocation(bytes)?;
    states
        .try_reserve_exact(count)
        .map_err(|_| DecodeError::allocation(bytes))
}

pub(super) fn charge_extent_clone(
    extent: &HiddenStateExtentSnapshot,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let bytes = extent
        .base_hidden_states
        .len()
        .checked_mul(size_of::<RowOrColumnStateSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    if bytes != 0 {
        budget.allocation(bytes)?;
        budget.retain(bytes)?;
    }
    Ok(())
}

pub(super) fn charge_hidden_states_clone(
    hidden_states: &HiddenStatesSnapshot,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    charge_extent_clone(hidden_states.column_hidden_state_extent(), budget)?;
    charge_extent_clone(hidden_states.row_hidden_state_extent(), budget)
}

pub(super) fn charge_owner_clone(
    owner: &HiddenStatesOwnerSnapshot,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    for hidden_states in &owner.hidden_states {
        charge_hidden_states_clone(hidden_states, budget)?;
    }
    Ok(())
}

pub(super) fn collect_states(
    states: impl IntoIterator<Item = RowOrColumnStateSnapshot>,
    maximum: usize,
) -> Result<Vec<RowOrColumnStateSnapshot>, DecodeError> {
    let mut result = Vec::new();
    let iterator = states.into_iter();
    if let Some(upper) = iterator.size_hint().1 {
        let reserve = upper.min(maximum);
        let bytes = reserve
            .checked_mul(size_of::<RowOrColumnStateSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        result
            .try_reserve_exact(reserve)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    for state in iterator {
        if result.len() >= maximum {
            let observed = result
                .len()
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            return Err(DecodeError::limit(DecodeLimit::States {
                observed,
                maximum,
            }));
        }
        result
            .try_reserve(1)
            .map_err(|_| DecodeError::allocation(size_of::<RowOrColumnStateSnapshot>()))?;
        result.push(state);
    }
    reject_duplicate_snapshot_uids(&result)?;
    Ok(result)
}

pub(super) fn collect_hidden_states(
    states: impl IntoIterator<Item = HiddenStatesSnapshot>,
    maximum: usize,
) -> Result<Vec<HiddenStatesSnapshot>, DecodeError> {
    let mut result = Vec::new();
    let iterator = states.into_iter();
    if let Some(upper) = iterator.size_hint().1 {
        let reserve = upper.min(maximum);
        let bytes = reserve
            .checked_mul(size_of::<HiddenStatesSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        result
            .try_reserve_exact(reserve)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    for state in iterator {
        if result.len() >= maximum {
            let observed = result
                .len()
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            return Err(DecodeError::limit(DecodeLimit::States {
                observed,
                maximum,
            }));
        }
        result
            .try_reserve(1)
            .map_err(|_| DecodeError::allocation(size_of::<HiddenStatesSnapshot>()))?;
        result.push(state);
    }
    let bytes = result
        .len()
        .checked_mul(size_of::<UuidSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(result.len())
        .map_err(|_| DecodeError::allocation(bytes))?;
    ids.extend(result.iter().map(|state| state.hidden_states_uid));
    ids.sort_unstable_by_key(|uid| uid_key(*uid));
    if ids.windows(2).any(|window| window[0] == window[1]) {
        return Err(DecodeError::invalid("duplicate hidden-state UUID"));
    }
    Ok(result)
}

pub(super) fn collect_u32(
    values: impl IntoIterator<Item = u32>,
    maximum: usize,
) -> Result<Vec<u32>, DecodeError> {
    let mut result = Vec::new();
    let iterator = values.into_iter();
    if let Some(upper) = iterator.size_hint().1 {
        let reserve = upper.min(maximum);
        let bytes = reserve
            .checked_mul(size_of::<u32>())
            .ok_or_else(DecodeError::projection)?;
        result
            .try_reserve_exact(reserve)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    for value in iterator {
        if result.len() >= maximum {
            let observed = result
                .len()
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            return Err(DecodeError::limit(DecodeLimit::States {
                observed,
                maximum,
            }));
        }
        result
            .try_reserve(1)
            .map_err(|_| DecodeError::allocation(size_of::<u32>()))?;
        result.push(value);
    }
    Ok(result)
}

fn reject_duplicate_snapshot_uids(states: &[RowOrColumnStateSnapshot]) -> Result<(), DecodeError> {
    let bytes = states
        .len()
        .checked_mul(size_of::<UuidSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(states.len())
        .map_err(|_| DecodeError::allocation(bytes))?;
    ids.extend(states.iter().map(|state| state.row_or_column_uid));
    ids.sort_unstable_by_key(|uid| uid_key(*uid));
    if ids.windows(2).any(|window| window[0] == window[1]) {
        return Err(DecodeError::invalid("duplicate row/column UUID"));
    }
    Ok(())
}

pub(super) fn reject_duplicate_row_state_uids(
    states: &[ParsedState<'_>],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let bytes = states
        .len()
        .checked_mul(size_of::<UuidSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    budget.allocation(bytes)?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(states.len())
        .map_err(|_| DecodeError::allocation(bytes))?;
    ids.extend(states.iter().map(|state| state.snapshot.row_or_column_uid));
    ids.sort_unstable_by_key(|uid| uid_key(*uid));
    if ids.windows(2).any(|window| window[0] == window[1]) {
        return Err(DecodeError::invalid("duplicate row/column UUID"));
    }
    Ok(())
}

pub(super) fn reject_duplicate_state_uids(
    states: &[ParsedHiddenStates<'_>],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let bytes = states
        .len()
        .checked_mul(size_of::<UuidSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    budget.allocation(bytes)?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(states.len())
        .map_err(|_| DecodeError::allocation(bytes))?;
    ids.extend(states.iter().map(|state| state.snapshot.hidden_states_uid));
    ids.sort_unstable_by_key(|uid| uid_key(*uid));
    if ids.windows(2).any(|window| window[0] == window[1]) {
        return Err(DecodeError::invalid("duplicate hidden-state UUID"));
    }
    Ok(())
}
