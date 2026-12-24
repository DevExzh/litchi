use super::{
    AxisDirection, DecodeError, DecodeLimit, DecodeOptions, DesiredAccounting, ExtentIndexEntry,
    HiddenStateExtentSnapshot, HiddenStatesOwnerSnapshot, HiddenStatesSnapshot,
    MAX_CONSTRUCTED_STATES, RewriteDesired, RowOrColumnStateSnapshot, TableInfoSnapshot,
    TableModelSnapshot, UidIndexEntry, size_of,
};

fn account_vec(
    length: usize,
    element_size: usize,
    allocations: &mut usize,
    owned_bytes: &mut usize,
) -> Result<(), DecodeError> {
    if length == 0 {
        return Ok(());
    }
    let bytes = length
        .checked_mul(element_size)
        .ok_or_else(DecodeError::projection)?;
    *owned_bytes = owned_bytes
        .checked_add(bytes)
        .ok_or_else(DecodeError::projection)?;
    *allocations = allocations
        .checked_add(1)
        .ok_or_else(DecodeError::projection)?;
    Ok(())
}

fn account_match_index(
    length: usize,
    match_bytes: &mut usize,
    match_allocations: &mut usize,
    match_work_bytes: &mut usize,
) -> Result<(), DecodeError> {
    if length == 0 {
        return Ok(());
    }
    let per_entry = size_of::<UidIndexEntry>()
        .checked_add(size_of::<bool>())
        .ok_or_else(DecodeError::projection)?;
    let bytes = length
        .checked_mul(per_entry)
        .ok_or_else(DecodeError::projection)?;
    // Preparation measures once and execution emits once. Emitting nested
    // envelopes also measures their child collection before writing, so four
    // bounded passes cover every index/bitmap allocation without accepting an
    // unaccounted graph-width multiplier.
    *match_bytes = match_bytes
        .checked_add(bytes.checked_mul(4).ok_or_else(DecodeError::projection)?)
        .ok_or_else(DecodeError::projection)?;
    *match_allocations = match_allocations
        .checked_add(8)
        .ok_or_else(DecodeError::projection)?;
    *match_work_bytes = match_work_bytes
        .checked_add(bytes.checked_mul(8).ok_or_else(DecodeError::projection)?)
        .ok_or_else(DecodeError::projection)?;
    Ok(())
}

fn account_row_state(
    _state: &RowOrColumnStateSnapshot,
    accounting: &mut DesiredAccounting,
) -> Result<(), DecodeError> {
    accounting.states = accounting
        .states
        .checked_add(1)
        .ok_or_else(DecodeError::projection)?;
    Ok(())
}

fn account_extent(
    extent: &HiddenStateExtentSnapshot,
    accounting: &mut DesiredAccounting,
) -> Result<(), DecodeError> {
    account_vec(
        extent.base_hidden_states.len(),
        size_of::<RowOrColumnStateSnapshot>(),
        &mut accounting.allocations,
        &mut accounting.owned_bytes,
    )?;
    account_match_index(
        extent.base_hidden_states.len(),
        &mut accounting.match_bytes,
        &mut accounting.match_allocations,
        &mut accounting.match_work_bytes,
    )?;
    // The prepared plan also retains one metadata record for every extent,
    // including an extent with no row records. Account this independently of
    // the row-index bytes so owner width cannot hide an extent-vector
    // allocation.
    let metadata_bytes = size_of::<ExtentIndexEntry>();
    accounting.match_bytes = accounting
        .match_bytes
        .checked_add(
            metadata_bytes
                .checked_mul(4)
                .ok_or_else(DecodeError::projection)?,
        )
        .ok_or_else(DecodeError::projection)?;
    accounting.match_allocations = accounting
        .match_allocations
        .checked_add(1)
        .ok_or_else(DecodeError::projection)?;
    accounting.match_work_bytes = accounting
        .match_work_bytes
        .checked_add(
            metadata_bytes
                .checked_mul(4)
                .ok_or_else(DecodeError::projection)?,
        )
        .ok_or_else(DecodeError::projection)?;
    for state in &extent.base_hidden_states {
        account_row_state(state, accounting)?;
    }
    Ok(())
}

fn account_hidden_states(
    hidden_states: &HiddenStatesSnapshot,
    accounting: &mut DesiredAccounting,
) -> Result<(), DecodeError> {
    if hidden_states.column_hidden_state_extent.direction() != AxisDirection::Column
        || hidden_states.row_hidden_state_extent.direction() != AxisDirection::Row
    {
        return Err(DecodeError::invalid(
            "hidden-state extent direction does not match axis",
        ));
    }
    accounting.states = accounting
        .states
        .checked_add(1)
        .ok_or_else(DecodeError::projection)?;
    account_extent(hidden_states.column_hidden_state_extent(), accounting)?;
    account_extent(hidden_states.row_hidden_state_extent(), accounting)?;
    Ok(())
}

fn account_owner(
    owner: &HiddenStatesOwnerSnapshot,
    accounting: &mut DesiredAccounting,
) -> Result<(), DecodeError> {
    accounting.owned_bytes = accounting
        .owned_bytes
        .checked_add(size_of::<HiddenStatesOwnerSnapshot>())
        .ok_or_else(DecodeError::projection)?;
    account_vec(
        owner.hidden_states.len(),
        size_of::<HiddenStatesSnapshot>(),
        &mut accounting.allocations,
        &mut accounting.owned_bytes,
    )?;
    account_match_index(
        owner.hidden_states.len(),
        &mut accounting.match_bytes,
        &mut accounting.match_allocations,
        &mut accounting.match_work_bytes,
    )?;
    for hidden_states in &owner.hidden_states {
        account_hidden_states(hidden_states, accounting)?;
    }
    Ok(())
}

pub(super) fn account_desired(desired: &RewriteDesired) -> Result<DesiredAccounting, DecodeError> {
    let mut accounting = DesiredAccounting::default();
    match desired {
        RewriteDesired::TableInfo(value) => {
            let _ = value;
        },
        RewriteDesired::TableModel(value) => {
            if let Some(owner) = value.hidden_states_owner.as_ref() {
                account_owner(owner, &mut accounting)?;
            }
        },
        RewriteDesired::HiddenStatesOwner(value) => account_owner(value, &mut accounting)?,
        RewriteDesired::HiddenStateExtent(value) => {
            account_extent(value, &mut accounting)?;
        },
        RewriteDesired::RowOrColumnState(value) => {
            let _ = value;
        },
    }
    Ok(accounting)
}

pub(super) fn validate_desired(
    desired: &RewriteDesired,
    options: DecodeOptions,
) -> Result<DesiredAccounting, DecodeError> {
    let accounting = account_desired(desired)?;
    validate_desired_accounting(accounting, options)?;
    Ok(accounting)
}

pub(super) fn validate_desired_accounting(
    accounting: DesiredAccounting,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if accounting.states > MAX_CONSTRUCTED_STATES || accounting.states > options.max_states {
        return Err(DecodeError::limit(DecodeLimit::States {
            observed: accounting.states,
            maximum: options.max_states.min(MAX_CONSTRUCTED_STATES),
        }));
    }
    if accounting.owned_bytes > options.max_retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
            observed: accounting.owned_bytes,
            maximum: options.max_retained_bytes,
        }));
    }
    if accounting.match_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
            observed: accounting.match_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    if accounting.match_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: accounting.match_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    // `build_rewrite_index_plan` reserves these collections immediately after
    // this validation. Check the conservative accounting before entering it so
    // a rejected rewrite cannot allocate its index storage first.
    let allocations = accounting
        .allocations
        .checked_add(accounting.match_allocations)
        .and_then(|value| value.checked_add(8))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
    if allocations > options.max_allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: allocations,
            maximum: options.max_allocations,
        }));
    }
    Ok(())
}

pub(super) fn validate_table_info_desired(
    _desired: &TableInfoSnapshot,
    _options: DecodeOptions,
) -> Result<(), DecodeError> {
    Ok(())
}

pub(super) fn validate_table_model_desired(
    desired: &TableModelSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut accounting = DesiredAccounting::default();
    if let Some(owner) = desired.hidden_states_owner.as_ref() {
        account_owner(owner, &mut accounting)?;
    }
    validate_desired_accounting(accounting, options)
}

pub(super) fn validate_owner_desired(
    desired: &HiddenStatesOwnerSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut accounting = DesiredAccounting::default();
    account_owner(desired, &mut accounting)?;
    validate_desired_accounting(accounting, options)
}

pub(super) fn validate_extent_desired(
    desired: &HiddenStateExtentSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut accounting = DesiredAccounting::default();
    account_extent(desired, &mut accounting)?;
    validate_desired_accounting(accounting, options)
}

pub(super) fn validate_row_state_desired(options: DecodeOptions) -> Result<(), DecodeError> {
    if options.max_states == 0 {
        return Err(DecodeError::limit(DecodeLimit::States {
            observed: 1,
            maximum: options.max_states,
        }));
    }
    Ok(())
}
