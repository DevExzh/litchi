use super::{
    Accounting, Budget, DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
    DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, DRAWABLE_HYPERLINK_FIELD, DRAWABLE_LOCKED_FIELD,
    DecodeError, DecodeLimit, DecodeOptions, MOVIE_SUPER_FIELD, NormalizedWrite, ParsedField,
    PropertyUpdate, parse_message, require_known_framing, size_of, unique_known, varint_len,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct RewriteMeasure {
    pub(super) output_bytes: usize,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    pub(super) output_scratch: usize,
    pub(super) measurement: Accounting,
    pub(super) measurement_depth: u32,
    pub(super) new_drawable_bytes: usize,
}

pub(super) fn measure_rewrite(
    source: &[u8],
    drawable: &[ParsedField],
    super_field: ParsedField,
    update: NormalizedWrite<'_>,
    accounting: Accounting,
    depth: u32,
    options: DecodeOptions,
) -> Result<RewriteMeasure, DecodeError> {
    let mut measurement_budget = Budget::new();
    let measured_root = parse_message(source, options, &mut measurement_budget, 1)?;
    let measured_super = unique_known(&measured_root, MOVIE_SUPER_FIELD, "TSD.MovieArchive.super")?;
    require_known_framing(source, measured_super, 2, "TSD.MovieArchive.super")?;
    let measured_drawable_source = &source[measured_super.value_start..measured_super.value_end];
    let _measured_drawable = parse_message(
        measured_drawable_source,
        options,
        &mut measurement_budget,
        2,
    )?;
    let original_drawable_len = super_field.value_end - super_field.value_start;
    let replacement = replacement_lengths(drawable, update)?;
    let new_drawable_len = replace_selected_length(original_drawable_len, drawable, replacement)?;
    let original_super_span = super_field.end - super_field.start;
    let new_super_span = length_field_len(MOVIE_SUPER_FIELD, new_drawable_len)?;
    let output_bytes = source
        .len()
        .checked_sub(original_super_span)
        .and_then(|value| value.checked_add(new_super_span))
        .ok_or_else(|| DecodeError::plain("movie properties output length overflow"))?;
    let current_count = selected_count(drawable);
    let candidate_count = current_count
        .checked_add(replacement.added_fields)
        .and_then(|value| value.checked_sub(replacement.removed_fields))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let candidate_fields = accounting
        .fields
        .checked_add(candidate_count)
        .and_then(|value| value.checked_sub(current_count))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
    let drawable_delta = new_drawable_len as isize - original_drawable_len as isize;
    let super_delta = new_super_span as isize - original_super_span as isize;
    let candidate_work = adjust_signed(accounting.work_bytes, drawable_delta)
        .and_then(|value| adjust_signed(value, super_delta))
        .and_then(|value| value.checked_add(output_bytes))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    let output_scratch = output_bytes
        .checked_mul(size_of::<ParsedField>())
        .and_then(|value| value.checked_mul(4))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let measurement = Accounting {
        fields: measurement_budget.fields,
        work_bytes: measurement_budget.work_bytes,
        allocations: measurement_budget.allocations,
        scratch_bytes: measurement_budget.scratch_bytes,
    };
    Ok(RewriteMeasure {
        output_bytes,
        candidate_fields,
        candidate_work,
        output_scratch,
        measurement,
        measurement_depth: measurement_budget.max_depth.max(depth),
        new_drawable_bytes: new_drawable_len,
    })
}

#[derive(Debug, Clone, Copy)]
struct ReplacementLengths {
    hyperlink: usize,
    locked: usize,
    aspect_ratio_locked: usize,
    accessibility_description: usize,
    added_fields: usize,
    removed_fields: usize,
}

fn replacement_lengths(
    fields: &[ParsedField],
    update: NormalizedWrite<'_>,
) -> Result<ReplacementLengths, DecodeError> {
    let hyperlink = replacement_string_len(fields, DRAWABLE_HYPERLINK_FIELD, update.hyperlink)?;
    let locked = replacement_bool_len(fields, DRAWABLE_LOCKED_FIELD, update.locked)?;
    let aspect_ratio_locked = replacement_bool_len(
        fields,
        DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
        update.aspect_ratio_locked,
    )?;
    let accessibility_description = replacement_string_len(
        fields,
        DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
        update.accessibility_description,
    )?;
    let mut added_fields = 0;
    let mut removed_fields = 0;
    for (field, length) in [
        (DRAWABLE_HYPERLINK_FIELD, hyperlink),
        (DRAWABLE_LOCKED_FIELD, locked),
        (DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, aspect_ratio_locked),
        (
            DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
            accessibility_description,
        ),
    ] {
        let present = fields.iter().any(|candidate| candidate.number == field);
        if !present && length != 0 {
            added_fields += 1;
        } else if present && length == 0 {
            removed_fields += 1;
        }
    }
    Ok(ReplacementLengths {
        hyperlink,
        locked,
        aspect_ratio_locked,
        accessibility_description,
        added_fields,
        removed_fields,
    })
}

fn replacement_string_len(
    fields: &[ParsedField],
    number: u32,
    update: PropertyUpdate<&str>,
) -> Result<usize, DecodeError> {
    let old = fields
        .iter()
        .find(|field| field.number == number)
        .map(|field| field.end - field.start);
    Ok(match update {
        PropertyUpdate::Preserve => old.unwrap_or(0),
        PropertyUpdate::Clear => 0,
        PropertyUpdate::Set(value) => length_field_len(number, value.len())?,
    })
}

fn replacement_bool_len(
    fields: &[ParsedField],
    number: u32,
    update: PropertyUpdate<bool>,
) -> Result<usize, DecodeError> {
    let old = fields
        .iter()
        .find(|field| field.number == number)
        .map(|field| field.end - field.start);
    Ok(match update {
        PropertyUpdate::Preserve => old.unwrap_or(0),
        PropertyUpdate::Clear => 0,
        PropertyUpdate::Set(_) => varint_len(u64::from(number << 3))
            .checked_add(1)
            .ok_or_else(|| DecodeError::plain("bool field length overflow"))?,
    })
}

fn selected_count(fields: &[ParsedField]) -> usize {
    fields
        .iter()
        .filter(|field| {
            matches!(
                field.number,
                DRAWABLE_HYPERLINK_FIELD
                    | DRAWABLE_LOCKED_FIELD
                    | DRAWABLE_ASPECT_RATIO_LOCKED_FIELD
                    | DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD
            )
        })
        .count()
}

fn replace_selected_length(
    original: usize,
    fields: &[ParsedField],
    replacement: ReplacementLengths,
) -> Result<usize, DecodeError> {
    let old = fields
        .iter()
        .filter(|field| {
            matches!(
                field.number,
                DRAWABLE_HYPERLINK_FIELD
                    | DRAWABLE_LOCKED_FIELD
                    | DRAWABLE_ASPECT_RATIO_LOCKED_FIELD
                    | DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD
            )
        })
        .map(|field| field.end - field.start)
        .try_fold(0usize, usize::checked_add)
        .ok_or_else(|| DecodeError::plain("movie properties drawable length overflow"))?;
    let replacement_total = fields
        .iter()
        .filter_map(|field| match field.number {
            DRAWABLE_HYPERLINK_FIELD => Some(replacement.hyperlink),
            DRAWABLE_LOCKED_FIELD => Some(replacement.locked),
            DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => Some(replacement.aspect_ratio_locked),
            DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD => Some(replacement.accessibility_description),
            _ => None,
        })
        .try_fold(0usize, usize::checked_add)
        .ok_or_else(|| DecodeError::plain("movie properties drawable length overflow"))?
        .checked_add(
            if fields
                .iter()
                .any(|field| field.number == DRAWABLE_HYPERLINK_FIELD)
            {
                0
            } else {
                replacement.hyperlink
            },
        )
        .and_then(|value| {
            value.checked_add(
                if fields
                    .iter()
                    .any(|field| field.number == DRAWABLE_LOCKED_FIELD)
                {
                    0
                } else {
                    replacement.locked
                },
            )
        })
        .and_then(|value| {
            value.checked_add(
                if fields
                    .iter()
                    .any(|field| field.number == DRAWABLE_ASPECT_RATIO_LOCKED_FIELD)
                {
                    0
                } else {
                    replacement.aspect_ratio_locked
                },
            )
        })
        .and_then(|value| {
            value.checked_add(
                if fields
                    .iter()
                    .any(|field| field.number == DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD)
                {
                    0
                } else {
                    replacement.accessibility_description
                },
            )
        })
        .ok_or_else(|| DecodeError::plain("movie properties drawable length overflow"))?;
    original
        .checked_sub(old)
        .and_then(|value| value.checked_add(replacement_total))
        .ok_or_else(|| DecodeError::plain("movie properties drawable length overflow"))
}

fn adjust_signed(value: usize, delta: isize) -> Option<usize> {
    if delta >= 0 {
        value.checked_add(delta as usize)
    } else {
        value.checked_sub(delta.unsigned_abs())
    }
}

pub(super) fn length_field_len(number: u32, payload: usize) -> Result<usize, DecodeError> {
    let key = number
        .checked_shl(3)
        .and_then(|value| value.checked_add(2))
        .ok_or_else(|| DecodeError::plain("length-delimited field key overflow"))?;
    let payload_u64 = u64::try_from(payload)
        .map_err(|_| DecodeError::plain("length-delimited payload length overflow"))?;
    varint_len(u64::from(key))
        .checked_add(varint_len(payload_u64))
        .and_then(|value| value.checked_add(payload))
        .ok_or_else(|| DecodeError::plain("length-delimited field length overflow"))
}

pub(super) fn emit_rewrite(
    source: &[u8],
    update: NormalizedWrite<'_>,
    expected: usize,
    options: DecodeOptions,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut budget = Budget::new();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "TSD.MovieArchive.super")?;
    require_known_framing(source, super_field, 2, "TSD.MovieArchive.super")?;
    let drawable_source = &source[super_field.value_start..super_field.value_end];
    let drawable = parse_message(drawable_source, options, &mut budget, 2)?;
    let replacement = replacement_lengths(&drawable, update)?;
    let new_drawable_len = replace_selected_length(drawable_source.len(), &drawable, replacement)?;
    let mut new_drawable = Vec::new();
    new_drawable
        .try_reserve_exact(new_drawable_len)
        .map_err(|_| DecodeError::allocation(new_drawable_len))?;
    emit_drawable(drawable_source, &drawable, update, &mut new_drawable)?;
    if new_drawable.len() != new_drawable_len {
        return Err(DecodeError::projection());
    }

    output
        .try_reserve_exact(expected)
        .map_err(|_| DecodeError::allocation(expected))?;
    for field in root.iter().copied() {
        if field.number == MOVIE_SUPER_FIELD {
            append_length_replacement(output, source, field, &new_drawable);
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    if output.len() != expected {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn emit_drawable(
    source: &[u8],
    fields: &[ParsedField],
    update: NormalizedWrite<'_>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut emitted = [false; 4];
    for field in fields.iter().copied() {
        let index = selected_index(field.number);
        if let Some(index) = index {
            if emitted[index] {
                return Err(DecodeError::duplicate("selected drawable field"));
            }
            emitted[index] = true;
            let value = match field.number {
                DRAWABLE_HYPERLINK_FIELD => emit_update_string(
                    output,
                    source,
                    field,
                    update.hyperlink,
                    DRAWABLE_HYPERLINK_FIELD,
                )?,
                DRAWABLE_LOCKED_FIELD => {
                    emit_update_bool(output, source, field, update.locked, DRAWABLE_LOCKED_FIELD)?
                },
                DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => emit_update_bool(
                    output,
                    source,
                    field,
                    update.aspect_ratio_locked,
                    DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
                )?,
                DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD => emit_update_string(
                    output,
                    source,
                    field,
                    update.accessibility_description,
                    DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
                )?,
                _ => false,
            };
            let _ = value;
        } else {
            output.extend_from_slice(&source[field.start..field.end]);
        }
    }
    if !emitted[0] {
        if let PropertyUpdate::Set(value) = update.hyperlink {
            append_string(output, DRAWABLE_HYPERLINK_FIELD, value)?;
        }
    }
    if !emitted[1] {
        if let PropertyUpdate::Set(value) = update.locked {
            append_bool(output, DRAWABLE_LOCKED_FIELD, value);
        }
    }
    if !emitted[2] {
        if let PropertyUpdate::Set(value) = update.aspect_ratio_locked {
            append_bool(output, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD, value);
        }
    }
    if !emitted[3] {
        if let PropertyUpdate::Set(value) = update.accessibility_description {
            append_string(output, DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD, value)?;
        }
    }
    Ok(())
}

fn selected_index(number: u32) -> Option<usize> {
    match number {
        DRAWABLE_HYPERLINK_FIELD => Some(0),
        DRAWABLE_LOCKED_FIELD => Some(1),
        DRAWABLE_ASPECT_RATIO_LOCKED_FIELD => Some(2),
        DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD => Some(3),
        _ => None,
    }
}

fn emit_update_string(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    update: PropertyUpdate<&str>,
    number: u32,
) -> Result<bool, DecodeError> {
    match update {
        PropertyUpdate::Preserve => output.extend_from_slice(&source[field.start..field.end]),
        PropertyUpdate::Set(value) => append_string(output, number, value)?,
        PropertyUpdate::Clear => {},
    }
    Ok(true)
}

fn emit_update_bool(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    update: PropertyUpdate<bool>,
    number: u32,
) -> Result<bool, DecodeError> {
    match update {
        PropertyUpdate::Preserve => output.extend_from_slice(&source[field.start..field.end]),
        PropertyUpdate::Set(value) => append_bool(output, number, value),
        PropertyUpdate::Clear => {},
    }
    Ok(true)
}

fn append_string(output: &mut Vec<u8>, number: u32, value: &str) -> Result<(), DecodeError> {
    append_varint(output, u64::from(number << 3 | 2));
    append_varint(
        output,
        u64::try_from(value.len()).map_err(|_| DecodeError::plain("string length overflow"))?,
    );
    output.extend_from_slice(value.as_bytes());
    Ok(())
}

pub(super) fn append_bool(output: &mut Vec<u8>, number: u32, value: bool) {
    append_varint(output, u64::from(number << 3));
    output.push(u8::from(value));
}

pub(super) fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn append_length_replacement(
    output: &mut Vec<u8>,
    source: &[u8],
    field: ParsedField,
    payload: &[u8],
) {
    output.extend_from_slice(&source[field.start..field.key_end]);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}
