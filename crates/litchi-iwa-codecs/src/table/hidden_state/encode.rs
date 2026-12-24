use super::{
    CfuuidSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    FILTER_SET_ENABLED_FIELD, FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD, FILTER_SET_OFFSETS_FIELD,
    FILTER_SET_TYPE_FIELD, FieldSpan, FilterSetSnapshot, HIDDEN_FORMULA_OWNER_ID_FIELD,
    HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD, HiddenStateFormulaOwnerSnapshot, MAX_CFUUID_BYTES,
    MAX_CONSTRUCTED_STATES, MAX_RECURSION, RewriteOutput, add_len, decode_filter_set,
    decode_hidden_state_formula_owner, emit_length_delimited, emit_length_delimited_header,
    emit_optional_bool, emit_varint_field, length_delimited_len, size_of, varint_field_len,
};

/// Measure a fresh type-6204 formula-owner payload without allocating output.
///
/// The returned report is the bounded resource charge used by
/// [`encode_hidden_state_formula_owner`], allowing a caller to charge its own
/// budget before asking this codec to allocate candidate bytes.
pub fn measure_hidden_state_formula_owner(
    value: &HiddenStateFormulaOwnerSnapshot,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    validate_hidden_state_formula_owner_for_encode(value)?;
    let output_bytes = canonical_hidden_state_formula_owner_len(value)?;
    let fields = canonical_hidden_state_formula_owner_fields(value)?;
    let report = canonical_encode_report(
        output_bytes,
        fields,
        canonical_hidden_state_formula_owner_depth(value),
        0,
        canonical_hidden_state_formula_owner_allocations(value, output_bytes, fields)?,
        canonical_hidden_state_formula_owner_retained_bytes(value, output_bytes)?,
        canonical_hidden_state_formula_owner_scratch_bytes(value, output_bytes, fields)?,
    )?;
    validate_canonical_encode_report(report, options)?;
    Ok(report)
}

/// Encode one fresh type-6204 formula-owner payload canonically.
///
/// The generated Buffa types stay outside the codec API.  The returned
/// [`RewriteOutput`] owns the canonical bytes and carries the complete finite
/// resource report used for the preflight and readback verification passes.
pub fn encode_hidden_state_formula_owner(
    value: &HiddenStateFormulaOwnerSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let report = measure_hidden_state_formula_owner(value, options)?;
    let output_bytes = report.output_bytes;

    let mut output = Vec::new();
    reserve_encode_output(&mut output, output_bytes)?;
    emit_hidden_state_formula_owner_canonical(value, &mut output)?;
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    let verify_options = canonical_encode_verify_options(report);
    let decoded = decode_hidden_state_formula_owner(&output, verify_options)?;
    if decoded != *value {
        return Err(DecodeError::projection());
    }
    Ok(RewriteOutput {
        bytes: output,
        report,
    })
}

/// Measure a fresh type-6220 filter-set payload without allocating output.
///
/// Filter rules and their other native envelopes are intentionally outside
/// this selected projection.  The report covers the bounded scalar/offset
/// view exposed by [`FilterSetSnapshot`].
pub fn measure_filter_set(
    value: &FilterSetSnapshot,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    validate_filter_set_for_encode(value)?;
    let output_bytes = canonical_filter_set_len(value)?;
    let fields = canonical_filter_set_fields(value)?;
    let report = canonical_encode_report(
        output_bytes,
        fields,
        1,
        value.filter_offsets.len(),
        canonical_filter_set_allocations(output_bytes, fields, value.filter_offsets.len())?,
        output_bytes,
        canonical_filter_set_scratch_bytes(output_bytes, fields, value.filter_offsets.len())?,
    )?;
    validate_canonical_encode_report(report, options)?;
    Ok(report)
}

/// Encode one fresh type-6220 filter-set payload canonically.
///
/// Filter rules and their other native envelopes are intentionally outside
/// this selected projection.  The helper emits the bounded scalar/offset
/// view exposed by [`FilterSetSnapshot`] and never exposes generated Buffa
/// values to callers.
pub fn encode_filter_set(
    value: &FilterSetSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let report = measure_filter_set(value, options)?;
    let output_bytes = report.output_bytes;

    let mut output = Vec::new();
    reserve_encode_output(&mut output, output_bytes)?;
    emit_filter_set_canonical(value, &mut output)?;
    if output.len() != output_bytes {
        return Err(DecodeError::projection());
    }
    let verify_options = canonical_encode_verify_options(report);
    let decoded = decode_filter_set(&output, verify_options)?;
    if decoded != *value {
        return Err(DecodeError::projection());
    }
    Ok(RewriteOutput {
        bytes: output,
        report,
    })
}

fn canonical_cfuuid_len(value: &CfuuidSnapshot) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    if let Some(bytes) = value.uuid_bytes.as_deref() {
        add_len(&mut total, length_delimited_len(1, bytes.len())?)?;
    }
    for (index, word) in value.words.into_iter().enumerate() {
        if let Some(word) = word {
            let number = u32::try_from(index + 2).map_err(|_| DecodeError::projection())?;
            add_len(&mut total, varint_field_len(number, u64::from(word)))?;
        }
    }
    Ok(total)
}

fn canonical_hidden_state_formula_owner_len(
    value: &HiddenStateFormulaOwnerSnapshot,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    if let Some(owner_id) = value.owner_id.as_ref() {
        add_len(
            &mut total,
            length_delimited_len(
                HIDDEN_FORMULA_OWNER_ID_FIELD,
                canonical_cfuuid_len(owner_id)?,
            )?,
        )?;
    }
    if let Some(needs_update) = value.needs_to_update_filter_set_for_import {
        add_len(
            &mut total,
            varint_field_len(
                HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD,
                u64::from(needs_update),
            ),
        )?;
    }
    Ok(total)
}

fn canonical_filter_set_len(value: &FilterSetSnapshot) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    if let Some(filter_type) = value.filter_type {
        add_len(
            &mut total,
            varint_field_len(FILTER_SET_TYPE_FIELD, filter_type as i64 as u64),
        )?;
    }
    if let Some(is_enabled) = value.is_enabled {
        add_len(
            &mut total,
            varint_field_len(FILTER_SET_ENABLED_FIELD, u64::from(is_enabled)),
        )?;
    }
    if let Some(needs_rewrite) = value.needs_formula_rewrite_for_import {
        add_len(
            &mut total,
            varint_field_len(
                FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD,
                u64::from(needs_rewrite),
            ),
        )?;
    }
    for offset in &value.filter_offsets {
        add_len(
            &mut total,
            varint_field_len(FILTER_SET_OFFSETS_FIELD, u64::from(*offset)),
        )?;
    }
    Ok(total)
}

fn canonical_cfuuid_fields(value: &CfuuidSnapshot) -> usize {
    usize::from(value.uuid_bytes.is_some())
        + value.words.into_iter().filter(Option::is_some).count()
}

fn canonical_hidden_state_formula_owner_fields(
    value: &HiddenStateFormulaOwnerSnapshot,
) -> Result<usize, DecodeError> {
    usize::from(value.owner_id.is_some())
        .checked_add(usize::from(
            value.needs_to_update_filter_set_for_import.is_some(),
        ))
        .and_then(|fields| {
            value.owner_id.as_ref().map_or(Some(fields), |owner_id| {
                fields.checked_add(canonical_cfuuid_fields(owner_id))
            })
        })
        .ok_or_else(DecodeError::projection)
}

fn canonical_filter_set_fields(value: &FilterSetSnapshot) -> Result<usize, DecodeError> {
    usize::from(value.filter_type.is_some())
        .checked_add(usize::from(value.is_enabled.is_some()))
        .and_then(|fields| {
            fields.checked_add(usize::from(
                value.needs_formula_rewrite_for_import.is_some(),
            ))
        })
        .and_then(|fields| fields.checked_add(value.filter_offsets.len()))
        .ok_or_else(DecodeError::projection)
}

fn canonical_hidden_state_formula_owner_depth(value: &HiddenStateFormulaOwnerSnapshot) -> u32 {
    if value.owner_id.is_some() { 2 } else { 1 }
}

fn canonical_scan_field_allocations(
    message_bytes: usize,
    fields: usize,
    max_fields: usize,
) -> Result<(usize, usize), DecodeError> {
    let mut capacity = (message_bytes / 2).min(max_fields).min(32);
    let mut allocations = usize::from(capacity != 0);
    let mut bytes = capacity
        .checked_mul(size_of::<FieldSpan>())
        .ok_or_else(DecodeError::projection)?;
    for index in 0..fields {
        if index == capacity {
            let remaining = max_fields
                .checked_sub(index)
                .ok_or_else(DecodeError::projection)?;
            let additional = capacity.max(1).min(remaining.max(1));
            capacity = capacity
                .checked_add(additional)
                .ok_or_else(DecodeError::projection)?;
            allocations = allocations
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            bytes = bytes
                .checked_add(
                    additional
                        .checked_mul(size_of::<FieldSpan>())
                        .ok_or_else(DecodeError::projection)?,
                )
                .ok_or_else(DecodeError::projection)?;
        }
    }
    Ok((allocations, bytes))
}

fn canonical_hidden_state_formula_owner_allocations(
    value: &HiddenStateFormulaOwnerSnapshot,
    output_bytes: usize,
    fields: usize,
) -> Result<usize, DecodeError> {
    let (mut allocations, _) = canonical_scan_field_allocations(output_bytes, fields, fields)?;
    if let Some(owner_id) = value.owner_id.as_ref() {
        let bytes = canonical_cfuuid_len(owner_id)?;
        let owner_fields = canonical_cfuuid_fields(owner_id);
        allocations = allocations
            .checked_add(canonical_scan_field_allocations(bytes, owner_fields, fields)?.0)
            .ok_or_else(DecodeError::projection)?;
        if owner_id.uuid_bytes.is_some() {
            allocations = allocations
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    allocations
        .checked_add(usize::from(output_bytes != 0))
        .ok_or_else(DecodeError::projection)
}

fn canonical_hidden_state_formula_owner_retained_bytes(
    value: &HiddenStateFormulaOwnerSnapshot,
    output_bytes: usize,
) -> Result<usize, DecodeError> {
    output_bytes
        .checked_add(
            value
                .owner_id
                .as_ref()
                .and_then(|owner_id| owner_id.uuid_bytes.as_ref())
                .map_or(0, Vec::len),
        )
        .ok_or_else(DecodeError::projection)
}

fn canonical_hidden_state_formula_owner_scratch_bytes(
    value: &HiddenStateFormulaOwnerSnapshot,
    output_bytes: usize,
    fields: usize,
) -> Result<usize, DecodeError> {
    let (_, mut scratch) = canonical_scan_field_allocations(output_bytes, fields, fields)?;
    if let Some(owner_id) = value.owner_id.as_ref() {
        let bytes = canonical_cfuuid_len(owner_id)?;
        let owner_fields = canonical_cfuuid_fields(owner_id);
        scratch = scratch
            .checked_add(canonical_scan_field_allocations(bytes, owner_fields, fields)?.1)
            .and_then(|value| value.checked_add(owner_id.uuid_bytes.as_ref().map_or(0, Vec::len)))
            .ok_or_else(DecodeError::projection)?;
    }
    output_bytes
        .checked_add(scratch)
        .ok_or_else(DecodeError::projection)
}

fn canonical_filter_set_allocations(
    output_bytes: usize,
    fields: usize,
    offsets: usize,
) -> Result<usize, DecodeError> {
    let (scan_allocations, _) = canonical_scan_field_allocations(output_bytes, fields, fields)?;
    scan_allocations
        .checked_add(usize::from(offsets != 0))
        .and_then(|value| value.checked_add(usize::from(output_bytes != 0)))
        .ok_or_else(DecodeError::projection)
}

fn canonical_filter_set_scratch_bytes(
    output_bytes: usize,
    fields: usize,
    offsets: usize,
) -> Result<usize, DecodeError> {
    let (_, scan_scratch) = canonical_scan_field_allocations(output_bytes, fields, fields)?;
    let offsets_scratch = offsets
        .checked_mul(size_of::<u32>())
        .ok_or_else(DecodeError::projection)?;
    output_bytes
        .checked_add(scan_scratch)
        .and_then(|value| value.checked_add(offsets_scratch))
        .ok_or_else(DecodeError::projection)
}

fn canonical_encode_report(
    output_bytes: usize,
    fields: usize,
    max_depth: u32,
    states: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
) -> Result<DecodeReport, DecodeError> {
    let work_bytes = output_bytes
        .checked_mul(4)
        .ok_or_else(DecodeError::projection)?;
    Ok(DecodeReport {
        input_bytes: 0,
        output_bytes,
        fields,
        work_bytes,
        max_depth,
        states,
        allocations,
        retained_bytes,
        scratch_bytes,
    })
}

fn validate_hidden_state_formula_owner_for_encode(
    value: &HiddenStateFormulaOwnerSnapshot,
) -> Result<(), DecodeError> {
    if let Some(owner_id) = value.owner_id.as_ref() {
        if let Some(bytes) = owner_id.uuid_bytes.as_deref() {
            if bytes.len() > MAX_CFUUID_BYTES {
                return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
                    observed: bytes.len(),
                    maximum: MAX_CFUUID_BYTES,
                }));
            }
            if owner_id.words.iter().any(Option::is_some) {
                let [Some(w0), Some(w1), Some(w2), Some(w3)] = owner_id.words else {
                    return Err(DecodeError::invalid(
                        "CFUUID bytes and partial word representation conflict",
                    ));
                };
                if bytes.len() != MAX_CFUUID_BYTES {
                    return Err(DecodeError::invalid(
                        "CFUUID bytes and word representation conflict",
                    ));
                }
                let encoded =
                    u128::from_be_bytes(bytes.try_into().map_err(|_| DecodeError::projection())?);
                let words = (u128::from(w2) << 96)
                    | (u128::from(w3) << 64)
                    | (u128::from(w1) << 32)
                    | u128::from(w0);
                if encoded != words {
                    return Err(DecodeError::invalid(
                        "CFUUID bytes and word representation conflict",
                    ));
                }
            }
        }
    }
    Ok(())
}

fn validate_filter_set_for_encode(value: &FilterSetSnapshot) -> Result<(), DecodeError> {
    if let Some(filter_type) = value.filter_type
        && !matches!(filter_type, 0 | 1)
    {
        return Err(DecodeError::invalid("filter-set type is out of range"));
    }
    if value.filter_offsets.len() > MAX_CONSTRUCTED_STATES {
        return Err(DecodeError::limit(DecodeLimit::States {
            observed: value.filter_offsets.len(),
            maximum: MAX_CONSTRUCTED_STATES,
        }));
    }
    Ok(())
}

fn validate_canonical_encode_report(
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    for (observed, maximum, limit) in [
        (
            report.output_bytes,
            options.max_output_bytes,
            DecodeLimit::OutputBytes {
                observed: report.output_bytes,
                maximum: options.max_output_bytes,
            },
        ),
        (
            report.fields,
            options.max_fields,
            DecodeLimit::Fields {
                observed: report.fields,
                maximum: options.max_fields,
            },
        ),
        (
            report.work_bytes,
            options.max_work_bytes,
            DecodeLimit::WorkBytes {
                observed: report.work_bytes,
                maximum: options.max_work_bytes,
            },
        ),
        (
            report.states,
            options.max_states.min(MAX_CONSTRUCTED_STATES),
            DecodeLimit::States {
                observed: report.states,
                maximum: options.max_states.min(MAX_CONSTRUCTED_STATES),
            },
        ),
        (
            report.allocations,
            options.max_allocations,
            DecodeLimit::Allocations {
                observed: report.allocations,
                maximum: options.max_allocations,
            },
        ),
        (
            report.retained_bytes,
            options.max_retained_bytes,
            DecodeLimit::RetainedBytes {
                observed: report.retained_bytes,
                maximum: options.max_retained_bytes,
            },
        ),
        (
            report.scratch_bytes,
            options.max_scratch_bytes,
            DecodeLimit::ScratchBytes {
                observed: report.scratch_bytes,
                maximum: options.max_scratch_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if report.max_depth > options.recursion_limit.min(MAX_RECURSION) {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: report.max_depth,
            maximum: options.recursion_limit.min(MAX_RECURSION),
        }));
    }
    Ok(())
}

fn reserve_encode_output(output: &mut Vec<u8>, bytes: usize) -> Result<(), DecodeError> {
    if bytes != 0 {
        output
            .try_reserve_exact(bytes)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    Ok(())
}

fn canonical_encode_verify_options(report: DecodeReport) -> DecodeOptions {
    DecodeOptions::new(
        report.output_bytes.max(1),
        report.output_bytes.max(1),
        report.fields,
        report.work_bytes,
        report.max_depth,
        report.states,
    )
    .with_max_allocations(report.allocations)
    .with_max_retained_bytes(report.retained_bytes)
    .with_max_scratch_bytes(report.scratch_bytes)
}

fn emit_cfuuid_canonical(value: &CfuuidSnapshot, output: &mut Vec<u8>) {
    if let Some(bytes) = value.uuid_bytes.as_deref() {
        emit_length_delimited(1, bytes, output);
    }
    for (index, word) in value.words.into_iter().enumerate() {
        if let Some(word) = word {
            let number = match index {
                0 => 2,
                1 => 3,
                2 => 4,
                3 => 5,
                _ => unreachable!("CFUUID has four native words"),
            };
            emit_varint_field(number, u64::from(word), output);
        }
    }
}

fn emit_hidden_state_formula_owner_canonical(
    value: &HiddenStateFormulaOwnerSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(owner_id) = value.owner_id.as_ref() {
        let owner_id_len = canonical_cfuuid_len(owner_id)?;
        emit_length_delimited_header(HIDDEN_FORMULA_OWNER_ID_FIELD, owner_id_len, output);
        emit_cfuuid_canonical(owner_id, output);
    }
    emit_optional_bool(
        HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD,
        value.needs_to_update_filter_set_for_import,
        output,
    );
    Ok(())
}

fn emit_filter_set_canonical(
    value: &FilterSetSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(filter_type) = value.filter_type {
        emit_varint_field(FILTER_SET_TYPE_FIELD, filter_type as i64 as u64, output);
    }
    emit_optional_bool(FILTER_SET_ENABLED_FIELD, value.is_enabled, output);
    emit_optional_bool(
        FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD,
        value.needs_formula_rewrite_for_import,
        output,
    );
    for offset in &value.filter_offsets {
        emit_varint_field(FILTER_SET_OFFSETS_FIELD, u64::from(*offset), output);
    }
    Ok(())
}
