use super::{
    DecodeError, DecodeLimit, DecodeOptions, FieldAction, WorkBudget, begin_scan, contains_u32,
    contains_u64, decode_cfuuid_in, decode_dependency_tracker_with_report,
    encoded_length_delimited_field_length, encoded_varint_field_length, finish_scan,
    patch_or_append_varint, rewrite_message, set_once, wire,
};

pub(super) fn measure_calculation_engine_output(
    source: &[u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(usize, usize), DecodeError> {
    let mut budget = begin_scan(source, options, work)?;
    let mut remaining = source;
    let mut output_bytes = 0usize;
    let mut membership_queries = 0usize;
    loop {
        let before = remaining.len();
        let Some(field) = wire::next_field(&mut remaining, &mut budget, 1)? else {
            break;
        };
        let raw_len = before
            .checked_sub(remaining.len())
            .ok_or_else(DecodeError::invalid)?;
        let encoded_len = if field.number == 2 {
            let tracker = field.bytes()?;
            let (payload_len, queries) = measure_tracker_output(
                tracker,
                owner_ids,
                internal_owner_ids,
                formula_count,
                options,
                work,
            )?;
            membership_queries = membership_queries
                .checked_add(queries)
                .ok_or_else(DecodeError::invalid)?;
            encoded_length_delimited_field_length(field.number, payload_len)?
        } else {
            raw_len
        };
        output_bytes = output_bytes
            .checked_add(encoded_len)
            .ok_or_else(DecodeError::invalid)?;
    }
    finish_scan(work, budget, source.len())?;
    if output_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    Ok((output_bytes, membership_queries))
}

fn measure_tracker_output(
    source: &[u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(usize, usize), DecodeError> {
    let (tracker, tracker_report) = decode_dependency_tracker_with_report(source, options)?;
    work.charge_report(tracker_report)?;
    let previous_count = tracker.number_of_formulas().unwrap_or_default();
    let replacement_count = previous_count
        .checked_sub(formula_count)
        .ok_or_else(DecodeError::invalid)?;
    let mut budget = begin_scan(source, options, work)?;
    let mut remaining = source;
    let mut output_bytes = 0usize;
    let mut membership_queries = 0usize;
    let mut count_present = false;
    loop {
        let before = remaining.len();
        let Some(field) = wire::next_field(&mut remaining, &mut budget, 1)? else {
            break;
        };
        let raw_len = before
            .checked_sub(remaining.len())
            .ok_or_else(DecodeError::invalid)?;
        match field.number {
            3 => {
                let map = field.bytes()?;
                let (payload, queries) =
                    measure_owner_map_output(map, internal_owner_ids, options, work)?;
                membership_queries = membership_queries
                    .checked_add(queries)
                    .ok_or_else(DecodeError::invalid)?;
                output_bytes = output_bytes
                    .checked_add(encoded_length_delimited_field_length(3, payload)?)
                    .ok_or_else(DecodeError::invalid)?;
            },
            5 => {
                let _ = field.varint()?;
                count_present = true;
                output_bytes = output_bytes
                    .checked_add(encoded_varint_field_length(5, replacement_count)?)
                    .ok_or_else(DecodeError::invalid)?;
            },
            6 => {
                let reference = field.bytes()?;
                membership_queries = membership_queries
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                let identifier = reference_identifier(reference, options, work)?;
                if !contains_u64(owner_ids, identifier, work)? {
                    output_bytes = output_bytes
                        .checked_add(encoded_length_delimited_field_length(6, reference.len())?)
                        .ok_or_else(DecodeError::invalid)?;
                }
            },
            _ => {
                output_bytes = output_bytes
                    .checked_add(raw_len)
                    .ok_or_else(DecodeError::invalid)?;
            },
        }
    }
    finish_scan(work, budget, source.len())?;
    if !count_present {
        output_bytes = output_bytes
            .checked_add(encoded_varint_field_length(5, replacement_count)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    if output_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    Ok((output_bytes, membership_queries))
}

fn measure_owner_map_output(
    source: &[u8],
    internal_owner_ids: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(usize, usize), DecodeError> {
    let mut budget = begin_scan(source, options, work)?;
    let mut remaining = source;
    let mut output_bytes = 0usize;
    let mut membership_queries = 0usize;
    loop {
        let before = remaining.len();
        let Some(field) = wire::next_field(&mut remaining, &mut budget, 1)? else {
            break;
        };
        let raw_len = before
            .checked_sub(remaining.len())
            .ok_or_else(DecodeError::invalid)?;
        if field.number == 1 {
            let entry = field.bytes()?;
            membership_queries = membership_queries
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
            let entry_id = owner_map_entry_internal_id(entry, options, work)?;
            if !contains_u32(internal_owner_ids, entry_id, work)? {
                output_bytes = output_bytes
                    .checked_add(encoded_length_delimited_field_length(1, entry.len())?)
                    .ok_or_else(DecodeError::invalid)?;
            }
        } else {
            output_bytes = output_bytes
                .checked_add(raw_len)
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    finish_scan(work, budget, source.len())?;
    Ok((output_bytes, membership_queries))
}

pub(super) fn assemble_calculation_engine_owner_removal(
    source: &[u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let mut removed_values = 0usize;
    let data = rewrite_message(source, options, work, |field, _raw, work| {
        if field.number != 2 {
            return Ok(FieldAction::Keep);
        }
        let tracker = field.bytes()?;
        let (tracker, removed) = rewrite_tracker(
            tracker,
            owner_ids,
            internal_owner_ids,
            formula_count,
            options,
            work,
        )?;
        removed_values = removed_values
            .checked_add(removed)
            .ok_or_else(DecodeError::invalid)?;
        Ok(FieldAction::LengthDelimited(tracker))
    })?;
    Ok((data, removed_values))
}

fn rewrite_tracker(
    source: &[u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let (tracker, tracker_report) = decode_dependency_tracker_with_report(source, options)?;
    work.charge_report(tracker_report)?;
    let previous_count = tracker.number_of_formulas().unwrap_or_default();
    let replacement_count = previous_count
        .checked_sub(formula_count)
        .ok_or_else(DecodeError::invalid)?;
    let mut removed_values = 0usize;
    let data = rewrite_message(source, options, work, |field, _raw, work| {
        match field.number {
            3 => {
                let map = field.bytes()?;
                let (map, removed) = rewrite_owner_map(map, internal_owner_ids, options, work)?;
                removed_values = removed_values
                    .checked_add(removed)
                    .ok_or_else(DecodeError::invalid)?;
                Ok(FieldAction::LengthDelimited(map))
            },
            6 => {
                let reference = field.bytes()?;
                let identifier = reference_identifier(reference, options, work)?;
                if contains_u64(owner_ids, identifier, work)? {
                    removed_values = removed_values
                        .checked_add(1)
                        .ok_or_else(DecodeError::invalid)?;
                    Ok(FieldAction::Remove)
                } else {
                    Ok(FieldAction::Keep)
                }
            },
            _ => Ok(FieldAction::Keep),
        }
    })?;
    let data = patch_or_append_varint(&data, 5, replacement_count, options, work)?;
    Ok((data, removed_values))
}

fn rewrite_owner_map(
    source: &[u8],
    internal_owner_ids: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let mut removed_values = 0usize;
    let data = rewrite_message(source, options, work, |field, _raw, work| {
        if field.number != 1 {
            return Ok(FieldAction::Keep);
        }
        let entry = field.bytes()?;
        let internal_owner_id = owner_map_entry_internal_id(entry, options, work)?;
        if contains_u32(internal_owner_ids, internal_owner_id, work)? {
            removed_values = removed_values
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
            Ok(FieldAction::Remove)
        } else {
            Ok(FieldAction::Keep)
        }
    })?;
    Ok((data, removed_values))
}

fn owner_map_entry_internal_id(
    source: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<u32, DecodeError> {
    let mut budget = begin_scan(source, options, work)?;
    let child_depth = 2;
    let mut internal_owner_id = None;
    let mut owner_id = false;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, &mut budget, 1)? {
        match field.number {
            1 => set_once(
                &mut internal_owner_id,
                wire::canonical_u32(field.varint()?)?,
            )?,
            2 => {
                let payload = field.bytes()?;
                decode_cfuuid_in(payload, &mut budget, child_depth)?;
                if owner_id {
                    return Err(DecodeError::invalid());
                }
                owner_id = true;
            },
            _ => {},
        }
    }
    finish_scan(work, budget, source.len())?;
    if !owner_id {
        return Err(DecodeError::invalid());
    }
    internal_owner_id.ok_or_else(DecodeError::invalid)
}

fn reference_identifier(
    source: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<u64, DecodeError> {
    let mut budget = begin_scan(source, options, work)?;
    let identifier = wire::decode_reference(source, &mut budget, 1)?.identifier();
    finish_scan(work, budget, source.len())?;
    Ok(identifier)
}
