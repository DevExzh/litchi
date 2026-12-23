use super::{DecodeError, DecodeLimit, DecodeOptions, size_of};

pub(super) fn lifecycle_planning_work(
    source_bytes: usize,
    output_bytes: usize,
    reply_count: usize,
    remap_count: usize,
    fingerprints: bool,
) -> Result<usize, DecodeError> {
    let fingerprint = if fingerprints { source_bytes } else { 0 };
    // Emission scans the outer payload and may parse every selected nested
    // reference more than once (identifier lookup, replacement, and UUID
    // verification). Six source-length passes are a conservative byte-work
    // ceiling for those bounded loops.
    let emission = source_bytes
        .checked_mul(6)
        .ok_or_else(DecodeError::invalid)?;
    let remap_lookups = remap_lookup_work(reply_count, remap_count)?
        .checked_mul(2)
        .ok_or_else(DecodeError::invalid)?;
    fingerprint
        .checked_add(source_bytes)
        .and_then(|work| work.checked_add(emission))
        .and_then(|work| work.checked_add(output_bytes))
        .and_then(|work| work.checked_add(remap_lookups))
        .ok_or_else(DecodeError::invalid)
}

#[derive(Debug, Clone, Copy)]
pub(super) struct RemapValidation {
    pub(super) scratch_bytes: usize,
    pub(super) allocations: usize,
    pub(super) work_bytes: usize,
}

pub(super) fn validate_remap_tables(
    source_ids: &[u64],
    remaps: &[(u64, u64)],
    options: DecodeOptions,
) -> Result<RemapValidation, DecodeError> {
    if remaps.len() > options.max_references {
        return Err(DecodeError::resource(DecodeLimit::References {
            observed: remaps.len(),
            maximum: options.max_references,
        }));
    }
    // Charge every validation loop, sort, and binary-search lookup before
    // allocating either sorted table. A low work ceiling must not become an
    // allocation probe for a large package-wide remap.
    let source_validation_work = source_ids
        .len()
        .checked_mul(size_of::<u64>())
        .ok_or_else(DecodeError::invalid)?;
    let remap_validation_work = remaps
        .len()
        .checked_mul(size_of::<(u64, u64)>())
        .ok_or_else(DecodeError::invalid)?;
    let source_sort_work = sort_work(source_ids.len())?;
    let replacement_sort_work = sort_work(remaps.len())?;
    let lookup_work = remap_lookup_work(source_ids.len(), remaps.len())?;
    let validation_work = source_validation_work
        .checked_add(remap_validation_work)
        .and_then(|work| work.checked_add(source_sort_work))
        .and_then(|work| work.checked_add(replacement_sort_work))
        .and_then(|work| work.checked_add(lookup_work))
        .ok_or_else(DecodeError::invalid)?;
    if validation_work > options.max_work_bytes {
        return Err(DecodeError::resource(DecodeLimit::Work {
            observed: validation_work,
            maximum: options.max_work_bytes,
        }));
    }

    for (index, remap) in remaps.iter().enumerate() {
        let (source, replacement) = *remap;
        if source == 0 || replacement == 0 {
            return Err(DecodeError::invalid());
        }
        if index != 0
            && remaps
                .get(index.checked_sub(1).ok_or_else(DecodeError::invalid)?)
                .is_some_and(|previous| previous.0 >= source)
        {
            return Err(DecodeError::invalid());
        }
    }

    let mut sorted_source_ids = Vec::new();
    sorted_source_ids
        .try_reserve_exact(source_ids.len())
        .map_err(|_error| {
            DecodeError::resource(DecodeLimit::Allocations {
                observed: 1,
                maximum: 0,
            })
        })?;
    sorted_source_ids.extend_from_slice(source_ids);
    sorted_source_ids.sort_unstable();
    if sorted_source_ids
        .windows(2)
        .any(|window| window[0] == 0 || window[0] == window[1])
        || sorted_source_ids
            .last()
            .is_some_and(|identifier| *identifier == 0)
    {
        return Err(DecodeError::invalid());
    }

    let mut sorted_replacements = Vec::new();
    sorted_replacements
        .try_reserve_exact(remaps.len())
        .map_err(|_error| {
            DecodeError::resource(DecodeLimit::Allocations {
                observed: 1,
                maximum: 0,
            })
        })?;
    sorted_replacements.extend(remaps.iter().map(|(_, replacement)| *replacement));
    sorted_replacements.sort_unstable();
    if sorted_replacements
        .windows(2)
        .any(|window| window[0] == 0 || window[0] == window[1])
        || sorted_replacements
            .last()
            .is_some_and(|identifier| *identifier == 0)
    {
        return Err(DecodeError::invalid());
    }

    Ok(RemapValidation {
        scratch_bytes: source_ids
            .len()
            .checked_mul(size_of::<u64>())
            .and_then(|bytes| {
                remaps
                    .len()
                    .checked_mul(size_of::<u64>())
                    .and_then(|other| bytes.checked_add(other))
            })
            .ok_or_else(DecodeError::invalid)?,
        allocations: usize::from(!source_ids.is_empty())
            .checked_add(usize::from(!remaps.is_empty()))
            .ok_or_else(DecodeError::invalid)?,
        work_bytes: validation_work,
    })
}

fn sort_work(length: usize) -> Result<usize, DecodeError> {
    if length <= 1 {
        return Ok(0);
    }
    let leading_zeroes =
        usize::try_from((length - 1).leading_zeros()).map_err(|_error| DecodeError::invalid())?;
    let bits = usize::try_from(usize::BITS)
        .map_err(|_error| DecodeError::invalid())?
        .checked_sub(leading_zeroes)
        .ok_or_else(DecodeError::invalid)?;
    length
        .checked_mul(bits)
        .and_then(|comparisons| comparisons.checked_mul(size_of::<u64>()))
        .ok_or_else(DecodeError::invalid)
}

fn remap_lookup_work(reply_count: usize, remap_count: usize) -> Result<usize, DecodeError> {
    if reply_count == 0 || remap_count == 0 {
        return Ok(0);
    }
    let search_length = remap_count
        .checked_add(1)
        .ok_or_else(DecodeError::invalid)?;
    let leading_zeroes =
        usize::try_from(search_length.leading_zeros()).map_err(|_error| DecodeError::invalid())?;
    let bits = usize::try_from(usize::BITS)
        .map_err(|_error| DecodeError::invalid())?
        .checked_sub(leading_zeroes)
        .ok_or_else(DecodeError::invalid)?;
    reply_count
        .checked_mul(bits)
        .and_then(|searches| searches.checked_mul(3))
        .and_then(|searches| searches.checked_mul(size_of::<(u64, u64)>()))
        .ok_or_else(DecodeError::invalid)
}
