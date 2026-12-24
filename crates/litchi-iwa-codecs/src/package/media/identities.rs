use core::mem::size_of;

use super::{
    COMPONENT_DATA_REFERENCE_FIELD, DecodeError, DecodeLimit, DecodeOptions, InvalidReason,
    OWNER_COUNT_FIELD, ROOT_COMPONENT_FIELD, ROOT_DATA_INFO_FIELD, ROOT_VERSIONED_COMPONENT_FIELD,
    ScanState, component_facts, data_info_facts, data_reference_facts, next_field, owner_facts,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ComponentIdentity<'source> {
    pub(super) versioned: bool,
    pub(super) identifier: u64,
    pub(super) locator: &'source str,
    pub(super) locator_hash: u64,
}

fn locator_hash(locator: &str) -> u64 {
    let mut hash = 0xcbf2_9ce4_8422_2325;
    for byte in locator.as_bytes() {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(0x0000_0100_0000_01b3);
    }
    hash
}

fn reserve_identity_slot<T>(
    keys: &mut Vec<T>,
    maximum: usize,
    limit: DecodeLimit,
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<(), DecodeError> {
    if keys.len() >= maximum {
        return Err(DecodeError::limited(limit));
    }
    state.work(size_of::<T>(), options)?;
    keys.try_reserve(1).map_err(|_error| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })
}

pub(super) fn sort_work(len: usize) -> usize {
    if len < 2 {
        return 0;
    }
    let levels = usize::BITS
        .saturating_sub((len.saturating_sub(1)).leading_zeros())
        .saturating_add(1);
    len.saturating_mul(levels as usize)
}

pub(super) fn finish_u64_identities(
    keys: &mut [u64],
    duplicate: InvalidReason,
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<(), DecodeError> {
    state.work(
        sort_work(keys.len()).saturating_mul(size_of::<u64>()),
        options,
    )?;
    keys.sort_unstable();
    if keys.windows(2).any(|window| window[0] == window[1]) {
        return Err(DecodeError::invalid(duplicate));
    }
    Ok(())
}

pub(super) fn finish_component_identities(
    keys: &mut Vec<ComponentIdentity<'_>>,
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<(), DecodeError> {
    let max_locator_bytes = keys.iter().map(|key| key.locator.len()).max().unwrap_or(0);
    let sort_comparisons = sort_work(keys.len());
    state.work(
        sort_comparisons.saturating_mul(size_of::<u64>().saturating_add(max_locator_bytes)),
        options,
    )?;
    keys.sort_unstable_by(|left, right| {
        left.versioned
            .cmp(&right.versioned)
            .then(left.identifier.cmp(&right.identifier))
            .then(left.locator_hash.cmp(&right.locator_hash))
            .then(left.locator.as_bytes().cmp(right.locator.as_bytes()))
    });
    for window in keys.windows(2) {
        let [left, right] = window else {
            continue;
        };
        if left.versioned == right.versioned
            && left.identifier == right.identifier
            && left.locator_hash == right.locator_hash
        {
            state.work(
                left.locator.len().saturating_add(right.locator.len()),
                options,
            )?;
            if left.locator == right.locator {
                return Err(DecodeError::invalid(InvalidReason::DuplicateComponent));
            }
        }
    }
    Ok(())
}

/// Validate duplicate identity keys with one bounded source pass.
///
/// The temporary identity vectors retain only fixed-width keys and borrowed
/// locator slices.  They are bounded by the same topology limits as the
/// streaming scan and use fallible reservation.  Sorting keys keeps the
/// duplicate audit linear in source bytes plus `O(n log n)` fixed-width key
/// comparisons; it no longer rescans the complete PackageMetadata payload for
/// every record.
pub(super) fn validate_unique_records(
    source: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<(), DecodeError> {
    let mut data_keys = Vec::new();
    let mut component_keys = Vec::new();
    let mut reference_keys = Vec::new();
    let mut owner_keys = Vec::new();
    state.work(source.len(), options)?;
    let mut root_offset = 0usize;
    while let Some(field) = next_field(source, root_offset)? {
        root_offset = field.end;
        match field.number {
            ROOT_DATA_INFO_FIELD => {
                let current = data_info_facts(field.payload(source))?;
                let observed = data_keys.len().saturating_add(1);
                reserve_identity_slot(
                    &mut data_keys,
                    options.max_data_records,
                    DecodeLimit::DataRecords {
                        observed,
                        maximum: options.max_data_records,
                    },
                    options,
                    state,
                )?;
                data_keys.push(current.identifier);
            },
            ROOT_COMPONENT_FIELD | ROOT_VERSIONED_COMPONENT_FIELD => {
                let current = component_facts(
                    field.payload(source),
                    field.number == ROOT_VERSIONED_COMPONENT_FIELD,
                )?;
                let observed = component_keys.len().saturating_add(1);
                reserve_identity_slot(
                    &mut component_keys,
                    options.max_components,
                    DecodeLimit::Components {
                        observed,
                        maximum: options.max_components,
                    },
                    options,
                    state,
                )?;
                component_keys.push(ComponentIdentity {
                    versioned: current.versioned,
                    identifier: current.identifier,
                    locator: current.effective_locator(),
                    locator_hash: locator_hash(current.effective_locator()),
                });
                validate_unique_component_references(
                    field.payload(source),
                    options,
                    state,
                    &mut reference_keys,
                    &mut owner_keys,
                )?;
            },
            _ => {},
        }
    }
    finish_u64_identities(
        &mut data_keys,
        InvalidReason::DuplicateDataInfo,
        options,
        state,
    )?;
    finish_component_identities(&mut component_keys, options, state)?;
    Ok(())
}

fn validate_unique_component_references(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    reference_keys: &mut Vec<u64>,
    owner_keys: &mut Vec<u64>,
) -> Result<(), DecodeError> {
    state.work(payload.len(), options)?;
    reference_keys.clear();
    let mut offset = 0usize;
    while let Some(field) = next_field(payload, offset)? {
        offset = field.end;
        if field.number != COMPONENT_DATA_REFERENCE_FIELD {
            continue;
        }
        let current = data_reference_facts(field.payload(payload))?;
        let observed = reference_keys.len().saturating_add(1);
        reserve_identity_slot(
            reference_keys,
            options.max_fields,
            DecodeLimit::Fields {
                observed,
                maximum: options.max_fields,
            },
            options,
            state,
        )?;
        reference_keys.push(current.data_identifier);
        validate_unique_owners(field.payload(payload), options, state, owner_keys)?;
    }
    finish_u64_identities(
        reference_keys,
        InvalidReason::DuplicateDataInfo,
        options,
        state,
    )?;
    Ok(())
}

fn validate_unique_owners(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    owner_keys: &mut Vec<u64>,
) -> Result<(), DecodeError> {
    state.work(payload.len(), options)?;
    owner_keys.clear();
    let mut offset = 0usize;
    while let Some(field) = next_field(payload, offset)? {
        offset = field.end;
        if field.number != OWNER_COUNT_FIELD {
            continue;
        }
        let current = owner_facts(field.payload(payload))?;
        let observed = owner_keys.len().saturating_add(1);
        reserve_identity_slot(
            owner_keys,
            options.max_owners,
            DecodeLimit::Owners {
                observed,
                maximum: options.max_owners,
            },
            options,
            state,
        )?;
        owner_keys.push(current.object_identifier);
    }
    finish_u64_identities(owner_keys, InvalidReason::DuplicateOwner, options, state)?;
    Ok(())
}
