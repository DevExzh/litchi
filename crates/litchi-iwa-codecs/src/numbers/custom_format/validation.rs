use super::{
    ARCHIVE_CONDITIONS_FIELD, Budget, CustomConditionSnapshot, CustomConditionWrite,
    CustomFormatListSnapshot, CustomFormatListWrite, CustomFormatSnapshot, CustomFormatWrite,
    DecodeError, FormatStructSnapshot, FormatStructWrite, MAX_CUSTOM_CONDITIONS,
    MAX_CUSTOM_NAME_BYTES, MAX_CUSTOM_PATTERN_BYTES, NATIVE_CUSTOM_DATE_TIME_FORMAT_TYPE,
    NATIVE_CUSTOM_FRACTION_SENTINEL, NATIVE_CUSTOM_NUMBER_FORMAT_TYPE,
    NATIVE_CUSTOM_TEXT_FORMAT_TYPE, Uuid, decode_uuid, list_uuid_payloads, next_raw_field,
    scan_condition, size_of,
};

/// Validate all condition payloads after the archive's final format family is
/// known.  The native schema allows the optional archive `format_type` to be
/// ordered after repeated conditions, so the first pass cannot always supply
/// the expected nested type.  This second pass is source-bounded and does not
/// allocate or expose any generated message.
pub(super) fn validate_condition_formats(
    source: &[u8],
    expected_format_type: u32,
    expected_conditions: usize,
) -> Result<(), DecodeError> {
    let mut budget = Budget::for_iterator(source);
    let mut cursor = 0usize;
    let mut conditions = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        if field.number == ARCHIVE_CONDITIONS_FIELD {
            if field.wire != 2 {
                return Err(DecodeError::invalid());
            }
            let payload = field.payload.ok_or_else(DecodeError::invalid)?;
            scan_condition(payload, 0, 0, expected_format_type, &mut budget)?;
            conditions = conditions.checked_add(1).ok_or_else(DecodeError::invalid)?;
        }
    }
    if conditions != expected_conditions {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

/// Reject zero UUIDs and duplicate registry keys before the lazy Buffa view is
/// forced.  The source scanner has already charged the input and field work;
/// this bounded comparison charge accounts for the additional pair checks.
pub(super) fn validate_unique_uuids(
    source: &[u8],
    count: usize,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if count < 2 {
        return Ok(());
    }
    let comparisons = count
        .checked_mul(count.saturating_sub(1))
        .and_then(|value| value.checked_div(2))
        .ok_or_else(DecodeError::invalid)?;
    budget.work(
        comparisons
            .checked_mul(size_of::<Uuid>())
            .ok_or_else(DecodeError::invalid)?,
    )?;

    let mut outer_index = 0usize;
    for payload in list_uuid_payloads(source) {
        let uuid = decode_uuid(payload?)?;
        let mut inner = list_uuid_payloads(source);
        for _ in 0..=outer_index {
            let _ = inner.next().ok_or_else(DecodeError::invalid)??;
        }
        for candidate in inner {
            if decode_uuid(candidate?)? == uuid {
                return Err(DecodeError::invalid());
            }
        }
        outer_index = outer_index
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
    }
    if outer_index != count {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn validate_name(value: &str) -> Result<(), DecodeError> {
    if value.is_empty()
        || value.len() > MAX_CUSTOM_NAME_BYTES
        || value.trim() != value
        || value.chars().any(char::is_control)
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn validate_pattern(value: &str) -> Result<(), DecodeError> {
    if value.is_empty()
        || value.len() > MAX_CUSTOM_PATTERN_BYTES
        || value.chars().any(char::is_control)
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn validate_pattern_for_type(
    pattern: &str,
    format_type: u32,
    contains_integer_token: bool,
) -> Result<(), DecodeError> {
    match format_type {
        NATIVE_CUSTOM_NUMBER_FORMAT_TYPE => {
            if !contains_integer_token
                || !pattern
                    .chars()
                    .any(|character| matches!(character, '#' | '0'))
            {
                return Err(DecodeError::invalid());
            }
        },
        NATIVE_CUSTOM_TEXT_FORMAT_TYPE => {
            if contains_integer_token {
                return Err(DecodeError::invalid());
            }
        },
        NATIVE_CUSTOM_DATE_TIME_FORMAT_TYPE => {
            if contains_integer_token
                || !pattern.chars().any(|character| {
                    matches!(
                        character,
                        'G' | 'y'
                            | 'Y'
                            | 'M'
                            | 'L'
                            | 'w'
                            | 'W'
                            | 'D'
                            | 'd'
                            | 'F'
                            | 'E'
                            | 'e'
                            | 'a'
                            | 'h'
                            | 'H'
                            | 'K'
                            | 'k'
                            | 'm'
                            | 's'
                            | 'S'
                    )
                })
            {
                return Err(DecodeError::invalid());
            }
        },
        _ => return Err(DecodeError::invalid()),
    }
    Ok(())
}

pub(super) const fn is_custom_format_type(value: u32) -> bool {
    matches!(
        value,
        NATIVE_CUSTOM_NUMBER_FORMAT_TYPE
            | NATIVE_CUSTOM_TEXT_FORMAT_TYPE
            | NATIVE_CUSTOM_DATE_TIME_FORMAT_TYPE
    )
}

fn validate_format_struct_write(write: FormatStructWrite<'_>) -> Result<(), DecodeError> {
    if !is_custom_format_type(write.format_type)
        || write.use_accounting_style
        || write.fraction_accuracy != NATIVE_CUSTOM_FRACTION_SENTINEL
        || write.scale_factor != 1.0
        || !write.scale_factor.is_finite()
        || write.requires_fraction_replacement
        || write.is_complex
        || (write.format_type != NATIVE_CUSTOM_NUMBER_FORMAT_TYPE && write.show_thousands_separator)
    {
        return Err(DecodeError::invalid());
    }
    validate_pattern(write.custom_format_string)?;
    validate_pattern_for_type(
        write.custom_format_string,
        write.format_type,
        write.contains_integer_token,
    )
}

fn validate_custom_condition_write(
    write: CustomConditionWrite<'_>,
    expected_format_type: u32,
) -> Result<(), DecodeError> {
    if write.condition_type > 4
        || write.condition_value.is_some() == write.condition_value_dbl.is_some()
        || write
            .condition_value
            .is_some_and(|value| !value.is_finite())
        || write
            .condition_value_dbl
            .is_some_and(|value| !value.is_finite())
        || write.condition_format.format_type() != expected_format_type
    {
        return Err(DecodeError::invalid());
    }
    validate_format_struct_write(write.condition_format)
}

pub(super) fn validate_custom_format_write(
    write: CustomFormatWrite<'_, '_>,
) -> Result<(), DecodeError> {
    validate_name(write.name)?;
    if !is_custom_format_type(write.format_type_pre_bnc)
        || write.format_type != write.format_type_pre_bnc
        || write.default_format.format_type() != write.format_type
        || (write.format_type != NATIVE_CUSTOM_NUMBER_FORMAT_TYPE && !write.conditions.is_empty())
        || write.conditions.len() > MAX_CUSTOM_CONDITIONS
    {
        return Err(DecodeError::invalid());
    }
    validate_format_struct_write(write.default_format)?;
    for condition in write.conditions {
        validate_custom_condition_write(*condition, write.format_type)?;
    }
    Ok(())
}

pub(super) fn validate_custom_format_list_write(
    write: CustomFormatListWrite<'_, '_>,
) -> Result<(), DecodeError> {
    if write.uuids.len() != write.custom_formats.len() {
        return Err(DecodeError::invalid());
    }
    for (index, uuid) in write.uuids.iter().copied().enumerate() {
        if uuid.lower == 0 || uuid.upper == 0 || write.uuids[index + 1..].contains(&uuid) {
            return Err(DecodeError::invalid());
        }
    }
    for custom_format in write.custom_formats {
        validate_custom_format_write(*custom_format)?;
    }
    Ok(())
}

pub(super) fn custom_format_matches_write(
    snapshot: CustomFormatSnapshot<'_>,
    write: CustomFormatWrite<'_, '_>,
) -> Result<bool, DecodeError> {
    if snapshot.name() != write.name()
        || snapshot.format_type() != write.format_type()
        || !format_values_match_write(snapshot.default_format(), write.default_format())
        || snapshot.condition_count() != write.conditions().len()
    {
        return Ok(false);
    }
    for (actual, expected) in snapshot.conditions().zip(write.conditions()) {
        let actual = actual?;
        if !condition_matches_write(actual, *expected)? {
            return Ok(false);
        }
    }
    Ok(true)
}

fn condition_matches_write(
    actual: CustomConditionSnapshot<'_>,
    expected: CustomConditionWrite<'_>,
) -> Result<bool, DecodeError> {
    Ok(actual.condition_type() == expected.condition_type()
        && actual.condition_value() == expected.condition_value()
        && actual.condition_value_dbl() == expected.condition_value_dbl()
        && format_values_match_write(actual.condition_format(), expected.condition_format()))
}

fn format_values_match_write(
    snapshot: FormatStructSnapshot<'_>,
    write: FormatStructWrite<'_>,
) -> bool {
    snapshot.format_type() == write.format_type()
        && snapshot.show_thousands_separator() == write.show_thousands_separator()
        && snapshot.use_accounting_style() == write.use_accounting_style()
        && snapshot.fraction_accuracy() == write.fraction_accuracy()
        && snapshot.custom_format_string() == write.custom_format_string()
        && snapshot.scale_factor() == write.scale_factor()
        && snapshot.requires_fraction_replacement() == write.requires_fraction_replacement()
        && snapshot.decimal_width() == write.decimal_width()
        && snapshot.min_integer_width() == write.min_integer_width()
        && snapshot.num_nonspace_integer_digits() == write.num_nonspace_integer_digits()
        && snapshot.num_nonspace_decimal_digits() == write.num_nonspace_decimal_digits()
        && snapshot.index_from_right_last_integer() == write.index_from_right_last_integer()
        && snapshot.num_hash_decimal_digits() == write.num_hash_decimal_digits()
        && snapshot.total_num_decimal_digits() == write.total_num_decimal_digits()
        && snapshot.is_complex() == write.is_complex()
        && snapshot.contains_integer_token() == write.contains_integer_token()
}

pub(super) fn custom_format_list_matches_write(
    snapshot: CustomFormatListSnapshot<'_>,
    write: CustomFormatListWrite<'_, '_>,
) -> Result<bool, DecodeError> {
    if snapshot.uuid_count() != write.uuids().len()
        || snapshot.format_count() != write.custom_formats().len()
    {
        return Ok(false);
    }
    for (actual, (expected_uuid, expected_format)) in snapshot.entries().zip(
        write
            .uuids()
            .iter()
            .copied()
            .zip(write.custom_formats().iter().copied()),
    ) {
        let actual = actual?;
        if actual.uuid() != expected_uuid
            || !custom_format_matches_write(actual.custom_format(), expected_format)?
        {
            return Ok(false);
        }
    }
    Ok(true)
}
