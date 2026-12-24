use super::{
    ARCHIVE_CONDITIONS_FIELD, ARCHIVE_DEFAULT_FORMAT_FIELD, ARCHIVE_FORMAT_TYPE_FIELD,
    ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD, ARCHIVE_NAME_FIELD, Budget, CONDITION_FORMAT_FIELD,
    CONDITION_TYPE_FIELD, CONDITION_VALUE_DBL_FIELD, CONDITION_VALUE_FIELD,
    CustomConditionSnapshot, CustomFormatListSnapshot, CustomFormatSnapshot, DecodeError,
    DecodeOptions, DecodeReport, FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
    FORMAT_CUSTOM_FORMAT_STRING_FIELD, FORMAT_DECIMAL_WIDTH_FIELD, FORMAT_FRACTION_ACCURACY_FIELD,
    FORMAT_HASH_DECIMAL_DIGITS_FIELD, FORMAT_INDEX_FROM_RIGHT_FIELD, FORMAT_IS_COMPLEX_FIELD,
    FORMAT_MAX_KNOWN_FIELD, FORMAT_MIN_INTEGER_WIDTH_FIELD, FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
    FORMAT_NONSPACE_INTEGER_DIGITS_FIELD, FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
    FORMAT_SCALE_FACTOR_FIELD, FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
    FORMAT_TOTAL_DECIMAL_DIGITS_FIELD, FORMAT_TYPE_FIELD, FORMAT_USE_ACCOUNTING_STYLE_FIELD,
    FormatStructSnapshot, LIST_CUSTOM_FORMATS_FIELD, LIST_UUIDS_FIELD, MAX_CUSTOM_CONDITIONS,
    NATIVE_CUSTOM_FRACTION_SENTINEL, NATIVE_CUSTOM_NUMBER_FORMAT_TYPE, as_bool, as_u32,
    buffa_custom_format_list_parity, buffa_custom_format_parity, buffa_format_parity,
    decode_uuid_with_budget, is_custom_format_type, read_key, read_length_payload,
    read_u32_advance, read_varint, scan_unknown_value, str, validate_condition_formats,
    validate_name, validate_pattern, validate_pattern_for_type, validate_unique_uuids,
};

/// Decode one custom `FormatStructArchive` pattern value.
pub fn decode_format_struct(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FormatStructSnapshot<'_>, DecodeError> {
    Ok(decode_format_struct_with_report(source, options)?.0)
}

/// Decode one custom format pattern and return exact resource use.
pub fn decode_format_struct_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FormatStructSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let (snapshot, _) = scan_format_struct(source, 0, 0, None, &mut budget)?;
    buffa_format_parity(source, snapshot, &mut budget)?;
    Ok((snapshot, budget.finish(0)))
}

/// Decode one native `FormatStructArchive` used by a custom archive.
pub use decode_format_struct as decode_format_struct_archive;

/// Decode one custom-format archive.
pub fn decode_custom_format(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CustomFormatSnapshot<'_>, DecodeError> {
    Ok(decode_custom_format_with_report(source, options)?.0)
}

/// Decode one custom-format archive and return exact resource use.
pub fn decode_custom_format_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CustomFormatSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = scan_custom_format(source, 0, 0, &mut budget)?;
    buffa_custom_format_parity(source, snapshot, &mut budget)?;
    Ok((snapshot, budget.finish(0)))
}

/// Native archive spelling for [`decode_custom_format`].
pub use decode_custom_format as decode_custom_format_archive;

/// Decode one custom-format registry.
pub fn decode_custom_format_list(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CustomFormatListSnapshot<'_>, DecodeError> {
    Ok(decode_custom_format_list_with_report(source, options)?.0)
}

/// Decode one custom-format registry and return exact resource use.
pub fn decode_custom_format_list_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CustomFormatListSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = scan_custom_format_list(source, 0, 0, &mut budget)?;
    if snapshot.uuid_count != snapshot.format_count {
        return Err(DecodeError::invalid());
    }
    validate_unique_uuids(source, snapshot.uuid_count, &mut budget)?;
    buffa_custom_format_list_parity(source, snapshot, &mut budget)?;
    Ok((snapshot, budget.finish(0)))
}

/// Native archive spelling for [`decode_custom_format_list`].
pub use decode_custom_format_list as decode_custom_format_list_archive;

fn scan_custom_format_list<'source>(
    source: &'source [u8],
    mut cursor: usize,
    depth: u32,
    budget: &mut Budget,
) -> Result<CustomFormatListSnapshot<'source>, DecodeError> {
    let mut uuid_count = 0usize;
    let mut format_count = 0usize;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        let value_start = cursor;
        match number {
            LIST_UUIDS_FIELD | LIST_CUSTOM_FORMATS_FIELD if wire == 2 => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                if number == LIST_UUIDS_FIELD {
                    uuid_count = uuid_count.checked_add(1).ok_or_else(DecodeError::invalid)?;
                    budget.reference()?;
                    let _ = decode_uuid_with_budget(payload, depth.saturating_add(1), budget)?;
                } else {
                    format_count = format_count
                        .checked_add(1)
                        .ok_or_else(DecodeError::invalid)?;
                    budget.format()?;
                    let _ = scan_custom_format(payload, 0, depth.saturating_add(1), budget)?;
                }
            },
            LIST_UUIDS_FIELD | LIST_CUSTOM_FORMATS_FIELD => return Err(DecodeError::invalid()),
            _ => {
                if number <= 2 {
                    return Err(DecodeError::invalid());
                }
                cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
            },
        }
        budget.field(
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
            depth,
        )?;
        if value_start > cursor || cursor > source.len() {
            return Err(DecodeError::invalid());
        }
    }
    Ok(CustomFormatListSnapshot {
        source,
        uuid_count,
        format_count,
    })
}

pub(super) fn scan_custom_format<'source>(
    source: &'source [u8],
    cursor: usize,
    depth: u32,
    budget: &mut Budget,
) -> Result<CustomFormatSnapshot<'source>, DecodeError> {
    let mut cursor = cursor;
    let mut name = None;
    let mut format_type_pre_bnc = None;
    let mut default_format = None;
    let mut conditions_start = source.len();
    let mut conditions = 0usize;
    let mut format_type = None;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        match number {
            ARCHIVE_NAME_FIELD if wire == 2 && name.is_none() => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                let value = str::from_utf8(payload).map_err(|_| DecodeError::invalid())?;
                validate_name(value)?;
                budget.text(payload.len())?;
                name = Some(value);
            },
            ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD if wire == 0 && format_type_pre_bnc.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                format_type_pre_bnc = Some(as_u32(value)?);
            },
            ARCHIVE_DEFAULT_FORMAT_FIELD if wire == 2 && default_format.is_none() => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                default_format =
                    Some(scan_format_struct(payload, 0, depth.saturating_add(1), None, budget)?.0);
            },
            ARCHIVE_CONDITIONS_FIELD if wire == 2 => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                if conditions == 0 {
                    conditions_start = start;
                }
                conditions = conditions.checked_add(1).ok_or_else(DecodeError::invalid)?;
                budget.condition()?;
                let _ = scan_condition(
                    payload,
                    0,
                    depth.saturating_add(1),
                    format_type_pre_bnc.unwrap_or(0),
                    budget,
                )?;
            },
            ARCHIVE_FORMAT_TYPE_FIELD if wire == 0 && format_type.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                format_type = Some(as_u32(value)?);
            },
            ARCHIVE_NAME_FIELD
            | ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD
            | ARCHIVE_DEFAULT_FORMAT_FIELD
            | ARCHIVE_CONDITIONS_FIELD
            | ARCHIVE_FORMAT_TYPE_FIELD => return Err(DecodeError::invalid()),
            _ => {
                if number <= ARCHIVE_FORMAT_TYPE_FIELD {
                    return Err(DecodeError::invalid());
                }
                cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
            },
        }
        budget.field(
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
            depth,
        )?;
    }
    let name = name.ok_or_else(DecodeError::invalid)?;
    let format_type_pre_bnc = format_type_pre_bnc.ok_or_else(DecodeError::invalid)?;
    let default_format = default_format.ok_or_else(DecodeError::invalid)?;
    let format_type = format_type.ok_or_else(DecodeError::invalid)?;
    if !is_custom_format_type(format_type_pre_bnc)
        || format_type != format_type_pre_bnc
        || default_format.format_type() != format_type
        || (format_type != NATIVE_CUSTOM_NUMBER_FORMAT_TYPE && conditions != 0)
        || conditions > MAX_CUSTOM_CONDITIONS
    {
        return Err(DecodeError::invalid());
    }
    if conditions != 0 {
        // Conditions may legally precede the archive's optional `format_type`
        // field.  Re-run only the bounded condition envelopes after the final
        // type is known so a mismatched nested family cannot reach Buffa.
        validate_condition_formats(source, format_type, conditions)?;
    }
    Ok(CustomFormatSnapshot {
        source,
        name,
        format_type_pre_bnc,
        default_format,
        conditions_start: if conditions == 0 {
            source.len()
        } else {
            conditions_start
        },
        conditions,
        format_type,
    })
}

pub(super) fn scan_condition<'source>(
    source: &'source [u8],
    cursor: usize,
    depth: u32,
    expected_format_type: u32,
    budget: &mut Budget,
) -> Result<CustomConditionSnapshot<'source>, DecodeError> {
    let mut cursor = cursor;
    let mut condition_type = None;
    let mut condition_value = None;
    let mut condition_format = None;
    let mut condition_value_dbl = None;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        match number {
            CONDITION_TYPE_FIELD if wire == 0 && condition_type.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_u32(value)?;
                if value > 4 {
                    return Err(DecodeError::invalid());
                }
                condition_type = Some(value);
            },
            CONDITION_VALUE_FIELD if wire == 5 && condition_value.is_none() => {
                let bytes = source
                    .get(cursor..cursor.checked_add(4).ok_or_else(DecodeError::invalid)?)
                    .ok_or_else(DecodeError::invalid)?;
                cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?;
                let value =
                    f32::from_le_bytes(bytes.try_into().map_err(|_| DecodeError::invalid())?);
                if !value.is_finite() {
                    return Err(DecodeError::invalid());
                }
                condition_value = Some(value);
            },
            CONDITION_FORMAT_FIELD if wire == 2 && condition_format.is_none() => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                condition_format = Some(
                    scan_format_struct(
                        payload,
                        0,
                        depth.saturating_add(1),
                        is_custom_format_type(expected_format_type).then_some(expected_format_type),
                        budget,
                    )?
                    .0,
                );
            },
            CONDITION_VALUE_DBL_FIELD if wire == 1 && condition_value_dbl.is_none() => {
                let bytes = source
                    .get(cursor..cursor.checked_add(8).ok_or_else(DecodeError::invalid)?)
                    .ok_or_else(DecodeError::invalid)?;
                cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?;
                let value =
                    f64::from_le_bytes(bytes.try_into().map_err(|_| DecodeError::invalid())?);
                if !value.is_finite() {
                    return Err(DecodeError::invalid());
                }
                condition_value_dbl = Some(value);
            },
            CONDITION_TYPE_FIELD
            | CONDITION_VALUE_FIELD
            | CONDITION_FORMAT_FIELD
            | CONDITION_VALUE_DBL_FIELD => return Err(DecodeError::invalid()),
            _ => {
                if number <= CONDITION_VALUE_DBL_FIELD {
                    return Err(DecodeError::invalid());
                }
                cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
            },
        }
        budget.field(
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
            depth,
        )?;
    }
    let condition_type = condition_type.ok_or_else(DecodeError::invalid)?;
    let condition_format = condition_format.ok_or_else(DecodeError::invalid)?;
    if condition_value.is_some() == condition_value_dbl.is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(CustomConditionSnapshot {
        source,
        condition_type,
        condition_value,
        condition_format,
        condition_value_dbl,
    })
}

fn scan_format_struct<'source>(
    source: &'source [u8],
    cursor: usize,
    depth: u32,
    expected_format_type: Option<u32>,
    budget: &mut Budget,
) -> Result<(FormatStructSnapshot<'source>, usize), DecodeError> {
    let mut cursor = cursor;
    let mut format_type = None;
    let mut show_thousands_separator = None;
    let mut use_accounting_style = None;
    let mut fraction_accuracy = None;
    let mut custom_format_string = None;
    let mut scale_factor = None;
    let mut requires_fraction_replacement = None;
    let mut decimal_width = None;
    let mut min_integer_width = None;
    let mut num_nonspace_integer_digits = None;
    let mut num_nonspace_decimal_digits = None;
    let mut index_from_right_last_integer = None;
    let mut num_hash_decimal_digits = None;
    let mut total_num_decimal_digits = None;
    let mut is_complex = None;
    let mut contains_integer_token = None;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        match number {
            FORMAT_TYPE_FIELD if wire == 0 && format_type.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_u32(value)?;
                if !is_custom_format_type(value)
                    || expected_format_type.is_some_and(|expected| expected != value)
                {
                    return Err(DecodeError::invalid());
                }
                format_type = Some(value);
            },
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD
                if wire == 0 && show_thousands_separator.is_none() =>
            {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                show_thousands_separator = Some(as_bool(value)?);
            },
            FORMAT_USE_ACCOUNTING_STYLE_FIELD if wire == 0 && use_accounting_style.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_bool(value)?;
                if value {
                    return Err(DecodeError::invalid());
                }
                use_accounting_style = Some(value);
            },
            FORMAT_FRACTION_ACCURACY_FIELD if wire == 0 && fraction_accuracy.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_u32(value)?;
                if value != NATIVE_CUSTOM_FRACTION_SENTINEL {
                    return Err(DecodeError::invalid());
                }
                fraction_accuracy = Some(value);
            },
            FORMAT_CUSTOM_FORMAT_STRING_FIELD if wire == 2 && custom_format_string.is_none() => {
                let (payload, end) = read_length_payload(source, cursor)?;
                cursor = end;
                let value = str::from_utf8(payload).map_err(|_| DecodeError::invalid())?;
                validate_pattern(value)?;
                budget.text(payload.len())?;
                custom_format_string = Some(value);
            },
            FORMAT_SCALE_FACTOR_FIELD if wire == 1 && scale_factor.is_none() => {
                let bytes = source
                    .get(cursor..cursor.checked_add(8).ok_or_else(DecodeError::invalid)?)
                    .ok_or_else(DecodeError::invalid)?;
                cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?;
                let value =
                    f64::from_le_bytes(bytes.try_into().map_err(|_| DecodeError::invalid())?);
                if !value.is_finite() || value != 1.0 {
                    return Err(DecodeError::invalid());
                }
                scale_factor = Some(value);
            },
            FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD
                if wire == 0 && requires_fraction_replacement.is_none() =>
            {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_bool(value)?;
                if value {
                    return Err(DecodeError::invalid());
                }
                requires_fraction_replacement = Some(value);
            },
            FORMAT_DECIMAL_WIDTH_FIELD if wire == 0 && decimal_width.is_none() => {
                decimal_width = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_MIN_INTEGER_WIDTH_FIELD if wire == 0 && min_integer_width.is_none() => {
                min_integer_width = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_NONSPACE_INTEGER_DIGITS_FIELD
                if wire == 0 && num_nonspace_integer_digits.is_none() =>
            {
                num_nonspace_integer_digits = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD
                if wire == 0 && num_nonspace_decimal_digits.is_none() =>
            {
                num_nonspace_decimal_digits = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_INDEX_FROM_RIGHT_FIELD
                if wire == 0 && index_from_right_last_integer.is_none() =>
            {
                index_from_right_last_integer = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_HASH_DECIMAL_DIGITS_FIELD if wire == 0 && num_hash_decimal_digits.is_none() => {
                num_hash_decimal_digits = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_TOTAL_DECIMAL_DIGITS_FIELD
                if wire == 0 && total_num_decimal_digits.is_none() =>
            {
                total_num_decimal_digits = Some(read_u32_advance(source, &mut cursor)?);
            },
            FORMAT_IS_COMPLEX_FIELD if wire == 0 && is_complex.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                let value = as_bool(value)?;
                if value {
                    return Err(DecodeError::invalid());
                }
                is_complex = Some(value);
            },
            FORMAT_CONTAINS_INTEGER_TOKEN_FIELD
                if wire == 0 && contains_integer_token.is_none() =>
            {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                contains_integer_token = Some(as_bool(value)?);
            },
            FORMAT_TYPE_FIELD
            | FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD
            | FORMAT_USE_ACCOUNTING_STYLE_FIELD
            | FORMAT_FRACTION_ACCURACY_FIELD
            | FORMAT_CUSTOM_FORMAT_STRING_FIELD
            | FORMAT_SCALE_FACTOR_FIELD
            | FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD
            | FORMAT_DECIMAL_WIDTH_FIELD
            | FORMAT_MIN_INTEGER_WIDTH_FIELD
            | FORMAT_NONSPACE_INTEGER_DIGITS_FIELD
            | FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD
            | FORMAT_INDEX_FROM_RIGHT_FIELD
            | FORMAT_HASH_DECIMAL_DIGITS_FIELD
            | FORMAT_TOTAL_DECIMAL_DIGITS_FIELD
            | FORMAT_IS_COMPLEX_FIELD
            | FORMAT_CONTAINS_INTEGER_TOKEN_FIELD => return Err(DecodeError::invalid()),
            _ => {
                if number <= FORMAT_MAX_KNOWN_FIELD {
                    return Err(DecodeError::invalid());
                }
                cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
            },
        }
        budget.field(
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
            depth,
        )?;
    }
    let snapshot = FormatStructSnapshot {
        source,
        format_type: format_type.ok_or_else(DecodeError::invalid)?,
        show_thousands_separator: show_thousands_separator.ok_or_else(DecodeError::invalid)?,
        use_accounting_style: use_accounting_style.ok_or_else(DecodeError::invalid)?,
        fraction_accuracy: fraction_accuracy.ok_or_else(DecodeError::invalid)?,
        custom_format_string: custom_format_string.ok_or_else(DecodeError::invalid)?,
        scale_factor: scale_factor.ok_or_else(DecodeError::invalid)?,
        requires_fraction_replacement: requires_fraction_replacement
            .ok_or_else(DecodeError::invalid)?,
        decimal_width: decimal_width.ok_or_else(DecodeError::invalid)?,
        min_integer_width: min_integer_width.ok_or_else(DecodeError::invalid)?,
        num_nonspace_integer_digits: num_nonspace_integer_digits
            .ok_or_else(DecodeError::invalid)?,
        num_nonspace_decimal_digits: num_nonspace_decimal_digits
            .ok_or_else(DecodeError::invalid)?,
        index_from_right_last_integer: index_from_right_last_integer
            .ok_or_else(DecodeError::invalid)?,
        num_hash_decimal_digits: num_hash_decimal_digits.ok_or_else(DecodeError::invalid)?,
        total_num_decimal_digits: total_num_decimal_digits.ok_or_else(DecodeError::invalid)?,
        is_complex: is_complex.ok_or_else(DecodeError::invalid)?,
        contains_integer_token: contains_integer_token.ok_or_else(DecodeError::invalid)?,
    };
    if snapshot.format_type != NATIVE_CUSTOM_NUMBER_FORMAT_TYPE && snapshot.show_thousands_separator
    {
        return Err(DecodeError::invalid());
    }
    validate_pattern_for_type(
        snapshot.custom_format_string,
        snapshot.format_type,
        snapshot.contains_integer_token,
    )?;
    Ok((snapshot, cursor))
}
