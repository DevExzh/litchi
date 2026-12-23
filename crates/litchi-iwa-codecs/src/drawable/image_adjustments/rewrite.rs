use super::{
    ArchiveScan, DecodeError, DecodeLimit, DecodeOptions, ENHANCE_FIELD, EXPOSURE_FIELD,
    IMAGE_ADJUSTMENTS_FIELD, ImageAdjustmentsSnapshot, ImageAdjustmentsWrite, NestedScan,
    ParseAccounting, RewriteExecutionLimits, RewriteExecutionRequirements, SATURATION_FIELD,
    parsed_fields_reservation, parsed_fields_scratch, scan_source_parts_with_storage, varint_len,
};

#[derive(Debug, Clone, Copy)]
struct NestedMeasure {
    bytes: usize,
    fields: usize,
    work: usize,
    max_depth: u32,
    vector_fields: usize,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct OutputMeasure {
    pub(super) bytes: usize,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

fn selected_index(number: u32) -> Option<usize> {
    match number {
        EXPOSURE_FIELD => Some(0),
        SATURATION_FIELD => Some(1),
        ENHANCE_FIELD => Some(2),
        _ => None,
    }
}

fn requested(write: ImageAdjustmentsWrite, index: usize) -> bool {
    match index {
        0 => write.exposure.is_some(),
        1 => write.saturation.is_some(),
        2 => write.enhance.is_some(),
        _ => false,
    }
}

fn nested_measure(
    payload_len: usize,
    fields: Option<&NestedScan>,
    write: ImageAdjustmentsWrite,
) -> Result<NestedMeasure, DecodeError> {
    let mut bytes = payload_len;
    let mut output_fields = fields.map_or(0, |scan| scan.accounting.fields);
    let mut work = fields.map_or(0, |scan| scan.accounting.work_bytes);
    let mut max_depth = fields.map_or(0, |scan| scan.accounting.max_depth);
    let mut vector_fields = fields.map_or(0, |scan| scan.fields.len());
    let mut seen = [false; 3];
    if let Some(scan) = fields {
        for field in scan.fields.iter().copied() {
            let Some(index) = selected_index(field.number) else {
                continue;
            };
            seen[index] = true;
            if requested(write, index) {
                continue;
            }
            bytes = bytes
                .checked_sub(field.end - field.start)
                .ok_or_else(DecodeError::projection)?;
            output_fields = output_fields
                .checked_sub(field.field_count)
                .ok_or_else(DecodeError::projection)?;
            vector_fields = vector_fields
                .checked_sub(1)
                .ok_or_else(DecodeError::projection)?;
            work = work
                .checked_sub(field.work_bytes)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    let additions = [
        (0, write.exposure.map(|_| fixed_field_len(EXPOSURE_FIELD))),
        (
            1,
            write.saturation.map(|_| fixed_field_len(SATURATION_FIELD)),
        ),
        (2, write.enhance.map(|_| varint_field_len(ENHANCE_FIELD, 1))),
    ];
    for (index, addition) in additions {
        if !seen[index] {
            if let Some(addition) = addition {
                bytes = bytes
                    .checked_add(addition)
                    .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
                output_fields = output_fields
                    .checked_add(1)
                    .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
                vector_fields = vector_fields
                    .checked_add(1)
                    .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
                work = work
                    .checked_add(addition)
                    .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
                max_depth = max_depth.max(2);
            }
        }
    }
    Ok(NestedMeasure {
        bytes,
        fields: output_fields,
        work,
        max_depth,
        vector_fields,
    })
}

pub(super) fn measure_output(
    source: &[u8],
    scan: &ArchiveScan<'_>,
    write: ImageAdjustmentsWrite,
) -> Result<OutputMeasure, DecodeError> {
    // Semantic equality is a byte-preserving no-op, including an explicitly
    // present empty field-14 message. Do not apply the normal "empty nested
    // payload removes its outer field" rule to that path.
    if snapshot_matches_write(scan.snapshot, write) {
        let (outer_capacity, outer_allocations) =
            parsed_fields_reservation(scan.outer.len(), scan.fields);
        let nested_vector_fields = scan.nested.as_ref().map_or(0, |nested| nested.fields.len());
        let (nested_capacity, nested_allocations) =
            parsed_fields_reservation(nested_vector_fields, scan.fields);
        let scratch_bytes = parsed_fields_scratch(outer_capacity)?
            .checked_add(parsed_fields_scratch(nested_capacity)?)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))?;
        let allocations = outer_allocations
            .checked_add(nested_allocations)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Allocations, usize::MAX, usize::MAX))?;
        return Ok(OutputMeasure {
            bytes: source.len(),
            fields: scan.fields,
            work: scan.work_bytes,
            max_depth: scan.max_depth,
            allocations,
            scratch_bytes,
        });
    }
    let outer_field = scan
        .outer
        .iter()
        .copied()
        .find(|field| field.number == IMAGE_ADJUSTMENTS_FIELD);
    let nested_payload_len = outer_field.map_or(0, |field| field.value_end - field.value_start);
    let nested = nested_measure(nested_payload_len, scan.nested.as_ref(), write)?;
    let mut bytes = source.len();
    let mut outer_fields = scan
        .outer
        .iter()
        .map(|field| field.field_count)
        .sum::<usize>();
    let mut outer_vector_fields = scan.outer.len();
    let mut outer_work = scan
        .outer
        .iter()
        .map(|field| field.work_bytes)
        .sum::<usize>();
    if let Some(field) = outer_field {
        if nested.bytes == 0 {
            bytes = bytes
                .checked_sub(field.end - field.start)
                .ok_or_else(DecodeError::projection)?;
            outer_fields = outer_fields
                .checked_sub(field.field_count)
                .ok_or_else(DecodeError::projection)?;
            outer_vector_fields = outer_vector_fields
                .checked_sub(1)
                .ok_or_else(DecodeError::projection)?;
            outer_work = outer_work
                .checked_sub(field.work_bytes)
                .ok_or_else(DecodeError::projection)?;
        } else {
            let replacement = length_delimited_field_len(IMAGE_ADJUSTMENTS_FIELD, nested.bytes);
            bytes = bytes
                .checked_sub(field.end - field.start)
                .and_then(|value| value.checked_add(replacement))
                .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
            outer_work = outer_work
                .checked_sub(field.work_bytes)
                .and_then(|value| value.checked_add(replacement))
                .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
        }
    } else if nested.bytes != 0 {
        let addition = length_delimited_field_len(IMAGE_ADJUSTMENTS_FIELD, nested.bytes);
        bytes = bytes
            .checked_add(addition)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
        outer_fields = outer_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        outer_vector_fields = outer_vector_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        outer_work = outer_work
            .checked_add(addition)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    }
    let fields = outer_fields
        .checked_add(nested.fields)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
    let work = outer_work
        .checked_add(nested.work)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    // Execution replays the candidate with `max_fields == fields`, so these
    // capacities are the exact reservations used by the candidate pass.
    let (outer_capacity, outer_allocations) =
        parsed_fields_reservation(outer_vector_fields, fields);
    let (nested_capacity, nested_allocations) =
        parsed_fields_reservation(nested.vector_fields, fields);
    let scratch_bytes = parsed_fields_scratch(outer_capacity)?
        .checked_add(parsed_fields_scratch(nested_capacity)?)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))?;
    let allocations = outer_allocations
        .checked_add(nested_allocations)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Allocations, usize::MAX, usize::MAX))?;
    Ok(OutputMeasure {
        bytes,
        fields,
        work,
        max_depth: scan.max_depth.max(nested.max_depth),
        allocations,
        scratch_bytes,
    })
}

fn fixed_field_len(number: u32) -> usize {
    varint_len(u64::from((number << 3) | 5)) + 4
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number << 3)) + varint_len(value)
}

fn length_delimited_field_len(number: u32, payload_len: usize) -> usize {
    varint_len(u64::from(number << 3 | 2)) + varint_len(payload_len as u64) + payload_len
}

pub(super) fn emit_rewrite(
    source: &[u8],
    write: ImageAdjustmentsWrite,
    expected: usize,
    options: DecodeOptions,
) -> Result<(Vec<u8>, ParseAccounting), DecodeError> {
    let scan = scan_source_parts_with_storage(
        source,
        options
            .with_max_input_bytes(source.len())
            .with_max_output_bytes(expected.max(source.len())),
    )?;
    let source_accounting = ParseAccounting {
        fields: scan.fields,
        work_bytes: scan.work_bytes,
        max_depth: scan.max_depth,
        allocations: scan.allocations,
        scratch_bytes: scan.scratch_bytes,
    };
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::allocation(expected))?;
    if snapshot_matches_write(scan.snapshot, write) {
        output.extend_from_slice(source);
        return Ok((output, source_accounting));
    }
    let outer_field = scan
        .outer
        .iter()
        .copied()
        .find(|field| field.number == IMAGE_ADJUSTMENTS_FIELD);
    for field in scan.outer.iter().copied() {
        if field.number != IMAGE_ADJUSTMENTS_FIELD {
            output.extend_from_slice(&source[field.start..field.end]);
            continue;
        }
        let nested_scan = scan.nested.as_ref();
        let payload = &source[field.value_start..field.value_end];
        let nested_expected = nested_measure(payload.len(), nested_scan, write)?.bytes;
        let nested_output = emit_nested(payload, nested_scan, write, nested_expected)?;
        if nested_output.is_empty() {
            continue;
        }
        append_varint(&mut output, u64::from((IMAGE_ADJUSTMENTS_FIELD << 3) | 2));
        append_varint(&mut output, nested_output.len() as u64);
        output.extend_from_slice(&nested_output);
    }
    if outer_field.is_none() {
        let nested_expected = nested_measure(0, None, write)?.bytes;
        if nested_expected != 0 {
            let nested_output = emit_nested(&[], None, write, nested_expected)?;
            append_varint(&mut output, u64::from((IMAGE_ADJUSTMENTS_FIELD << 3) | 2));
            append_varint(&mut output, nested_output.len() as u64);
            output.extend_from_slice(&nested_output);
        }
    }
    if output.len() != expected {
        return Err(DecodeError::projection());
    }
    Ok((output, source_accounting))
}

fn emit_nested(
    source: &[u8],
    scan: Option<&NestedScan>,
    write: ImageAdjustmentsWrite,
    expected: usize,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::allocation(expected))?;
    let mut seen = [false; 3];
    if let Some(scan) = scan {
        for field in scan.fields.iter().copied() {
            let Some(index) = selected_index(field.number) else {
                output.extend_from_slice(&source[field.start..field.end]);
                continue;
            };
            seen[index] = true;
            let Some(value) = (match index {
                0 => write.exposure.map(|value| (value.to_bits(), 0u8)),
                1 => write.saturation.map(|value| (value.to_bits(), 0u8)),
                2 => write.enhance.map(|value| (u32::from(value), 1u8)),
                _ => None,
            }) else {
                continue;
            };
            output.extend_from_slice(&source[field.start..field.value_start]);
            if value.1 == 0 {
                output.extend_from_slice(&value.0.to_le_bytes());
            } else {
                append_varint(&mut output, u64::from(value.0));
            }
        }
    }
    if !seen[0] {
        if let Some(value) = write.exposure {
            append_fixed(&mut output, EXPOSURE_FIELD, value);
        }
    }
    if !seen[1] {
        if let Some(value) = write.saturation {
            append_fixed(&mut output, SATURATION_FIELD, value);
        }
    }
    if !seen[2] {
        if let Some(value) = write.enhance {
            append_varint(&mut output, u64::from(ENHANCE_FIELD << 3));
            append_varint(&mut output, u64::from(value));
        }
    }
    if output.len() != expected {
        return Err(DecodeError::projection());
    }
    Ok(output)
}

pub(super) fn snapshot_matches_write(
    snapshot: ImageAdjustmentsSnapshot<'_>,
    write: ImageAdjustmentsWrite,
) -> bool {
    snapshot.exposure == write.exposure
        && snapshot.saturation == write.saturation
        && snapshot.enhance == write.enhance
}

fn append_fixed(output: &mut Vec<u8>, number: u32, value: f32) {
    append_varint(output, u64::from((number << 3) | 5));
    output.extend_from_slice(&value.to_bits().to_le_bytes());
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

pub(super) fn check_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::OutputBytes,
            requirements.output_bytes,
            limits.output_bytes,
        ));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::limit(
            DecodeLimit::Fields,
            requirements.fields,
            limits.fields,
        ));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::Work,
            requirements.work_bytes,
            limits.work_bytes,
        ));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limit(
            DecodeLimit::Nesting,
            requirements.max_depth as usize,
            limits.max_depth as usize,
        ));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limit(
            DecodeLimit::Allocations,
            requirements.allocations,
            limits.allocations,
        ));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::Retained,
            requirements.retained_bytes,
            limits.retained_bytes,
        ));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::Scratch,
            requirements.scratch_bytes,
            limits.scratch_bytes,
        ));
    }
    Ok(())
}

pub(super) fn check_options_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.fields > options.max_fields {
        return Err(DecodeError::limit(
            DecodeLimit::Fields,
            requirements.fields,
            options.max_fields,
        ));
    }
    if requirements.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::Work,
            requirements.work_bytes,
            options.max_work_bytes,
        ));
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::nesting(
            requirements.max_depth,
            options.recursion_limit,
        ));
    }
    Ok(())
}
