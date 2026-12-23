use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, END_FIELD, LEGACY_LOOP_FIELD,
    MODERN_LOOP_FIELD, MoviePlaybackSnapshot, MoviePlaybackWrite, OutputMeasure, POSTER_FIELD,
    ParseAccounting, ParsedField, RewriteExecutionLimits, RewriteExecutionRequirements,
    START_FIELD, SUPER_FIELD, VOLUME_FIELD, parse_root, parsed_fields_scratch, varint_len,
};

pub(super) fn measure_output(
    source: &[u8],
    fields: &[ParsedField],
    source_scan: ParseAccounting,
    write: MoviePlaybackWrite,
) -> Result<OutputMeasure, DecodeError> {
    let mut length = source.len();
    let mut output_fields = source_scan.fields;
    let mut output_work = source_scan.work_bytes;
    let mut seen = [false; 6];
    for field in fields.iter().copied() {
        let index = match field.number {
            START_FIELD => Some(0),
            END_FIELD => Some(1),
            POSTER_FIELD => Some(2),
            LEGACY_LOOP_FIELD => Some(3),
            VOLUME_FIELD => Some(4),
            MODERN_LOOP_FIELD => Some(5),
            _ => None,
        };
        if let Some(index) = index {
            seen[index] = true;
        }
        let keep = match field.number {
            START_FIELD => write.start_time.is_some(),
            END_FIELD | SUPER_FIELD => true,
            POSTER_FIELD => write.poster_time.is_some(),
            VOLUME_FIELD => write.volume.is_some(),
            LEGACY_LOOP_FIELD | MODERN_LOOP_FIELD => write.loop_mode.is_some(),
            _ => true,
        };
        let replacement = if keep {
            match field.number {
                START_FIELD | END_FIELD | POSTER_FIELD | VOLUME_FIELD => {
                    fixed_field_len_value(field.number, 4)
                },
                LEGACY_LOOP_FIELD | MODERN_LOOP_FIELD => {
                    varint_field_len_for_loop(field.number, write.loop_mode.unwrap_or(0))
                },
                _ => field.end - field.start,
            }
        } else {
            0
        };
        let old_len = field.end - field.start;
        if keep {
            length = length
                .checked_sub(old_len)
                .and_then(|length| length.checked_add(replacement))
                .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
            if field.field_count == 1 {
                output_work = output_work
                    .checked_sub(field.work_bytes)
                    .and_then(|work| work.checked_add(replacement))
                    .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
            }
        } else {
            length = length
                .checked_sub(old_len)
                .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
            output_fields = output_fields
                .checked_sub(field.field_count)
                .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
            output_work = output_work
                .checked_sub(field.work_bytes)
                .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
        }
    }
    if !seen[0] && write.start_time.is_some() {
        let added = fixed_field_len_value(START_FIELD, 4);
        length = length
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
        output_fields = output_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        output_work = output_work
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    }
    if !seen[2] && write.poster_time.is_some() {
        let added = fixed_field_len_value(POSTER_FIELD, 4);
        length = length
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
        output_fields = output_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        output_work = output_work
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    }
    if !seen[4] && write.volume.is_some() {
        let added = fixed_field_len_value(VOLUME_FIELD, 4);
        length = length
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
        output_fields = output_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        output_work = output_work
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    }
    if !seen[3] && !seen[5] && write.loop_mode.is_some() {
        let added = varint_field_len_for_loop(MODERN_LOOP_FIELD, write.loop_mode.unwrap_or(0));
        length = length
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::OutputBytes, usize::MAX, 0))?;
        output_fields = output_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, 0))?;
        output_work = output_work
            .checked_add(added)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, 0))?;
    }
    let candidate_capacity = length.min(output_fields);
    Ok(OutputMeasure {
        bytes: length,
        fields: output_fields,
        work: output_work,
        scratch_bytes: parsed_fields_scratch(candidate_capacity)?,
    })
}

fn fixed_field_len_value(number: u32, bytes: usize) -> usize {
    varint_len(u64::from(number << 3 | 5)) + bytes
}
fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number << 3)) + varint_len(value)
}

fn varint_field_len_for_loop(number: u32, value: i32) -> usize {
    varint_field_len(number, loop_encoded_value(number, value))
}

fn loop_encoded_value(number: u32, value: i32) -> u64 {
    if number == LEGACY_LOOP_FIELD {
        u64::from(value as u32)
    } else {
        value as i64 as u64
    }
}

pub(super) fn emit_rewrite(
    source: &[u8],
    write: MoviePlaybackWrite,
    expected: usize,
    options: DecodeOptions,
) -> Result<(Vec<u8>, ParseAccounting), DecodeError> {
    let (fields, accounting) = parse_root(
        source,
        options
            .with_max_input_bytes(source.len())
            .with_max_output_bytes(expected.max(source.len())),
        &mut Budget::default(),
    )?;
    let mut output = Vec::new();
    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::allocation(expected))?;
    let mut seen = [false; 6];
    for field in fields.iter().copied() {
        let index = match field.number {
            START_FIELD => Some(0),
            END_FIELD => Some(1),
            POSTER_FIELD => Some(2),
            LEGACY_LOOP_FIELD => Some(3),
            VOLUME_FIELD => Some(4),
            MODERN_LOOP_FIELD => Some(5),
            _ => None,
        };
        if let Some(index) = index {
            seen[index] = true;
        }
        let keep = match field.number {
            START_FIELD => write.start_time.is_some(),
            END_FIELD | SUPER_FIELD => true,
            POSTER_FIELD => write.poster_time.is_some(),
            VOLUME_FIELD => write.volume.is_some(),
            LEGACY_LOOP_FIELD | MODERN_LOOP_FIELD => write.loop_mode.is_some(),
            _ => true,
        };
        if !keep {
            continue;
        }
        match field.number {
            START_FIELD => {
                append_fixed(&mut output, source, field, write.start_time.unwrap_or(0.0))
            },
            END_FIELD => append_fixed(&mut output, source, field, write.end_time),
            POSTER_FIELD => {
                append_fixed(&mut output, source, field, write.poster_time.unwrap_or(0.0))
            },
            VOLUME_FIELD => append_fixed(&mut output, source, field, write.volume.unwrap_or(0.0)),
            LEGACY_LOOP_FIELD | MODERN_LOOP_FIELD => {
                output.extend_from_slice(&source[field.start..field.value_start]);
                append_varint(
                    &mut output,
                    loop_encoded_value(field.number, write.loop_mode.unwrap_or(0)),
                );
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
    }
    if !seen[0] {
        if let Some(value) = write.start_time {
            append_new_fixed(&mut output, START_FIELD, value);
        }
    }
    if !seen[2] {
        if let Some(value) = write.poster_time {
            append_new_fixed(&mut output, POSTER_FIELD, value);
        }
    }
    if !seen[4] {
        if let Some(value) = write.volume {
            append_new_fixed(&mut output, VOLUME_FIELD, value);
        }
    }
    if !seen[3] && !seen[5] {
        if let Some(value) = write.loop_mode {
            append_varint(&mut output, u64::from(MODERN_LOOP_FIELD << 3));
            append_varint(&mut output, loop_encoded_value(MODERN_LOOP_FIELD, value));
        }
    }
    if output.len() != expected {
        return Err(DecodeError::projection());
    }
    Ok((output, accounting))
}

pub(super) fn snapshot_matches_write(
    snapshot: MoviePlaybackSnapshot,
    write: MoviePlaybackWrite,
) -> bool {
    snapshot.start_time == write.start_time
        && snapshot.end_time == write.end_time
        && snapshot.poster_time == write.poster_time
        && snapshot.loop_mode == write.loop_mode
        && snapshot.volume == write.volume
}

fn append_fixed(output: &mut Vec<u8>, source: &[u8], field: ParsedField, value: f32) {
    output.extend_from_slice(&source[field.start..field.value_start]);
    output.extend_from_slice(&value.to_bits().to_le_bytes());
}
fn append_new_fixed(output: &mut Vec<u8>, number: u32, value: f32) {
    append_varint(output, u64::from(number << 3 | 5));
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
