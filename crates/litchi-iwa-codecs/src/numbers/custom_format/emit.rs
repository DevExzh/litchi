use super::{
    ARCHIVE_CONDITIONS_FIELD, ARCHIVE_DEFAULT_FORMAT_FIELD, ARCHIVE_FORMAT_TYPE_FIELD,
    ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD, ARCHIVE_NAME_FIELD, CONDITION_FORMAT_FIELD,
    CONDITION_TYPE_FIELD, CONDITION_VALUE_DBL_FIELD, CONDITION_VALUE_FIELD, CustomConditionWrite,
    CustomFormatListWrite, CustomFormatWrite, DecodeError, FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
    FORMAT_CUSTOM_FORMAT_STRING_FIELD, FORMAT_DECIMAL_WIDTH_FIELD, FORMAT_FRACTION_ACCURACY_FIELD,
    FORMAT_HASH_DECIMAL_DIGITS_FIELD, FORMAT_INDEX_FROM_RIGHT_FIELD, FORMAT_IS_COMPLEX_FIELD,
    FORMAT_MIN_INTEGER_WIDTH_FIELD, FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
    FORMAT_NONSPACE_INTEGER_DIGITS_FIELD, FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
    FORMAT_SCALE_FACTOR_FIELD, FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
    FORMAT_TOTAL_DECIMAL_DIGITS_FIELD, FORMAT_TYPE_FIELD, FORMAT_USE_ACCOUNTING_STYLE_FIELD,
    FormatStructWrite, LIST_CUSTOM_FORMATS_FIELD, LIST_UUIDS_FIELD, UUID_LOWER_FIELD,
    UUID_UPPER_FIELD, Uuid, condition_canonical_len, condition_rewrite_len,
    custom_format_canonical_len, custom_format_rewrite_len, format_struct_canonical_len,
    format_struct_rewrite_len, next_raw_field, uuid_canonical_len,
};

pub(super) fn emit_custom_format_canonical(
    output: &mut Vec<u8>,
    write: CustomFormatWrite<'_, '_>,
) -> Result<(), DecodeError> {
    emit_length_field(output, ARCHIVE_NAME_FIELD, write.name.as_bytes())?;
    emit_varint_field(
        output,
        ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD,
        u64::from(write.format_type_pre_bnc),
    )?;
    emit_nested_format_field(output, ARCHIVE_DEFAULT_FORMAT_FIELD, write.default_format)?;
    for condition in write.conditions {
        emit_nested_condition_field(output, *condition)?;
    }
    emit_varint_field(
        output,
        ARCHIVE_FORMAT_TYPE_FIELD,
        u64::from(write.format_type),
    )
}

pub(super) fn emit_custom_format_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: CustomFormatWrite<'_, '_>,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    let mut condition = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        match field.number {
            ARCHIVE_NAME_FIELD => {
                emit_length_field(output, ARCHIVE_NAME_FIELD, write.name.as_bytes())?
            },
            ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD => emit_varint_field(
                output,
                ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD,
                u64::from(write.format_type_pre_bnc),
            )?,
            ARCHIVE_DEFAULT_FORMAT_FIELD => emit_nested_format_rewrite(
                output,
                field.payload.ok_or_else(DecodeError::invalid)?,
                write.default_format,
            )?,
            ARCHIVE_CONDITIONS_FIELD => {
                let current = *write
                    .conditions
                    .get(condition)
                    .ok_or_else(DecodeError::invalid)?;
                condition += 1;
                emit_nested_condition_rewrite(
                    output,
                    field.payload.ok_or_else(DecodeError::invalid)?,
                    current,
                )?;
            },
            ARCHIVE_FORMAT_TYPE_FIELD => emit_varint_field(
                output,
                ARCHIVE_FORMAT_TYPE_FIELD,
                u64::from(write.format_type),
            )?,
            _ => output.extend_from_slice(
                source
                    .get(field.start..field.end)
                    .ok_or_else(DecodeError::invalid)?,
            ),
        }
    }
    if condition != write.conditions.len() {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn emit_custom_format_list_canonical(
    output: &mut Vec<u8>,
    write: CustomFormatListWrite<'_, '_>,
) -> Result<(), DecodeError> {
    for uuid in write.uuids {
        emit_nested_uuid_field(output, *uuid)?;
    }
    for custom_format in write.custom_formats {
        let length = custom_format_canonical_len(*custom_format)?;
        emit_key(output, LIST_CUSTOM_FORMATS_FIELD, 2)?;
        emit_varint(
            output,
            u64::try_from(length).map_err(|_| DecodeError::invalid())?,
        );
        emit_custom_format_canonical(output, *custom_format)?;
    }
    Ok(())
}

pub(super) fn emit_custom_format_list_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: CustomFormatListWrite<'_, '_>,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    let mut uuid = 0usize;
    let mut format = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        match field.number {
            LIST_UUIDS_FIELD => {
                let value = *write.uuids.get(uuid).ok_or_else(DecodeError::invalid)?;
                uuid += 1;
                emit_nested_uuid_field(output, value)?;
            },
            LIST_CUSTOM_FORMATS_FIELD => {
                let value = *write
                    .custom_formats
                    .get(format)
                    .ok_or_else(DecodeError::invalid)?;
                format += 1;
                let payload = field.payload.ok_or_else(DecodeError::invalid)?;
                let length = custom_format_rewrite_len(payload, value)?;
                emit_key(output, LIST_CUSTOM_FORMATS_FIELD, 2)?;
                emit_varint(
                    output,
                    u64::try_from(length).map_err(|_| DecodeError::invalid())?,
                );
                emit_custom_format_rewrite(output, payload, value)?;
            },
            _ => output.extend_from_slice(
                source
                    .get(field.start..field.end)
                    .ok_or_else(DecodeError::invalid)?,
            ),
        }
    }
    if uuid != write.uuids.len() || format != write.custom_formats.len() {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn emit_nested_uuid_field(output: &mut Vec<u8>, uuid: Uuid) -> Result<(), DecodeError> {
    let length = uuid_canonical_len(uuid)?;
    emit_key(output, LIST_UUIDS_FIELD, 2)?;
    emit_varint(
        output,
        u64::try_from(length).map_err(|_| DecodeError::invalid())?,
    );
    emit_varint_field(output, UUID_LOWER_FIELD, uuid.lower)?;
    emit_varint_field(output, UUID_UPPER_FIELD, uuid.upper)
}

fn emit_nested_format_field(
    output: &mut Vec<u8>,
    number: u32,
    write: FormatStructWrite<'_>,
) -> Result<(), DecodeError> {
    let length = format_struct_canonical_len(write)?;
    emit_key(output, number, 2)?;
    emit_varint(
        output,
        u64::try_from(length).map_err(|_| DecodeError::invalid())?,
    );
    emit_format_canonical(output, write)
}

fn emit_nested_format_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: FormatStructWrite<'_>,
) -> Result<(), DecodeError> {
    let length = format_struct_rewrite_len(source, write)?;
    emit_key(output, ARCHIVE_DEFAULT_FORMAT_FIELD, 2)?;
    emit_varint(
        output,
        u64::try_from(length).map_err(|_| DecodeError::invalid())?,
    );
    emit_format_rewrite(output, source, write)
}

fn emit_nested_condition_field(
    output: &mut Vec<u8>,
    write: CustomConditionWrite<'_>,
) -> Result<(), DecodeError> {
    let length = condition_canonical_len(write)?;
    emit_key(output, ARCHIVE_CONDITIONS_FIELD, 2)?;
    emit_varint(
        output,
        u64::try_from(length).map_err(|_| DecodeError::invalid())?,
    );
    emit_condition_canonical(output, write)
}

fn emit_nested_condition_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: CustomConditionWrite<'_>,
) -> Result<(), DecodeError> {
    let length = condition_rewrite_len(source, write)?;
    emit_key(output, ARCHIVE_CONDITIONS_FIELD, 2)?;
    emit_varint(
        output,
        u64::try_from(length).map_err(|_| DecodeError::invalid())?,
    );
    emit_condition_rewrite(output, source, write)
}

fn emit_format_canonical(
    output: &mut Vec<u8>,
    write: FormatStructWrite<'_>,
) -> Result<(), DecodeError> {
    emit_varint_field(output, FORMAT_TYPE_FIELD, u64::from(write.format_type))?;
    emit_varint_field(
        output,
        FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(write.show_thousands_separator),
    )?;
    emit_varint_field(
        output,
        FORMAT_USE_ACCOUNTING_STYLE_FIELD,
        u64::from(write.use_accounting_style),
    )?;
    emit_varint_field(
        output,
        FORMAT_FRACTION_ACCURACY_FIELD,
        u64::from(write.fraction_accuracy),
    )?;
    emit_length_field(
        output,
        FORMAT_CUSTOM_FORMAT_STRING_FIELD,
        write.custom_format_string.as_bytes(),
    )?;
    emit_fixed64_field(
        output,
        FORMAT_SCALE_FACTOR_FIELD,
        write.scale_factor.to_bits(),
    )?;
    emit_varint_field(
        output,
        FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
        u64::from(write.requires_fraction_replacement),
    )?;
    emit_varint_field(
        output,
        FORMAT_DECIMAL_WIDTH_FIELD,
        u64::from(write.decimal_width),
    )?;
    emit_varint_field(
        output,
        FORMAT_MIN_INTEGER_WIDTH_FIELD,
        u64::from(write.min_integer_width),
    )?;
    emit_varint_field(
        output,
        FORMAT_NONSPACE_INTEGER_DIGITS_FIELD,
        u64::from(write.num_nonspace_integer_digits),
    )?;
    emit_varint_field(
        output,
        FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
        u64::from(write.num_nonspace_decimal_digits),
    )?;
    emit_varint_field(
        output,
        FORMAT_INDEX_FROM_RIGHT_FIELD,
        u64::from(write.index_from_right_last_integer),
    )?;
    emit_varint_field(
        output,
        FORMAT_HASH_DECIMAL_DIGITS_FIELD,
        u64::from(write.num_hash_decimal_digits),
    )?;
    emit_varint_field(
        output,
        FORMAT_TOTAL_DECIMAL_DIGITS_FIELD,
        u64::from(write.total_num_decimal_digits),
    )?;
    emit_varint_field(output, FORMAT_IS_COMPLEX_FIELD, u64::from(write.is_complex))?;
    emit_varint_field(
        output,
        FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
        u64::from(write.contains_integer_token),
    )
}

fn emit_format_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: FormatStructWrite<'_>,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        match field.number {
            FORMAT_TYPE_FIELD => {
                emit_varint_field(output, FORMAT_TYPE_FIELD, u64::from(write.format_type))?
            },
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => emit_varint_field(
                output,
                FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
                u64::from(write.show_thousands_separator),
            )?,
            FORMAT_USE_ACCOUNTING_STYLE_FIELD => emit_varint_field(
                output,
                FORMAT_USE_ACCOUNTING_STYLE_FIELD,
                u64::from(write.use_accounting_style),
            )?,
            FORMAT_FRACTION_ACCURACY_FIELD => emit_varint_field(
                output,
                FORMAT_FRACTION_ACCURACY_FIELD,
                u64::from(write.fraction_accuracy),
            )?,
            FORMAT_CUSTOM_FORMAT_STRING_FIELD => emit_length_field(
                output,
                FORMAT_CUSTOM_FORMAT_STRING_FIELD,
                write.custom_format_string.as_bytes(),
            )?,
            FORMAT_SCALE_FACTOR_FIELD => emit_fixed64_field(
                output,
                FORMAT_SCALE_FACTOR_FIELD,
                write.scale_factor.to_bits(),
            )?,
            FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD => emit_varint_field(
                output,
                FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
                u64::from(write.requires_fraction_replacement),
            )?,
            FORMAT_DECIMAL_WIDTH_FIELD => emit_varint_field(
                output,
                FORMAT_DECIMAL_WIDTH_FIELD,
                u64::from(write.decimal_width),
            )?,
            FORMAT_MIN_INTEGER_WIDTH_FIELD => emit_varint_field(
                output,
                FORMAT_MIN_INTEGER_WIDTH_FIELD,
                u64::from(write.min_integer_width),
            )?,
            FORMAT_NONSPACE_INTEGER_DIGITS_FIELD => emit_varint_field(
                output,
                FORMAT_NONSPACE_INTEGER_DIGITS_FIELD,
                u64::from(write.num_nonspace_integer_digits),
            )?,
            FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD => emit_varint_field(
                output,
                FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
                u64::from(write.num_nonspace_decimal_digits),
            )?,
            FORMAT_INDEX_FROM_RIGHT_FIELD => emit_varint_field(
                output,
                FORMAT_INDEX_FROM_RIGHT_FIELD,
                u64::from(write.index_from_right_last_integer),
            )?,
            FORMAT_HASH_DECIMAL_DIGITS_FIELD => emit_varint_field(
                output,
                FORMAT_HASH_DECIMAL_DIGITS_FIELD,
                u64::from(write.num_hash_decimal_digits),
            )?,
            FORMAT_TOTAL_DECIMAL_DIGITS_FIELD => emit_varint_field(
                output,
                FORMAT_TOTAL_DECIMAL_DIGITS_FIELD,
                u64::from(write.total_num_decimal_digits),
            )?,
            FORMAT_IS_COMPLEX_FIELD => {
                emit_varint_field(output, FORMAT_IS_COMPLEX_FIELD, u64::from(write.is_complex))?
            },
            FORMAT_CONTAINS_INTEGER_TOKEN_FIELD => emit_varint_field(
                output,
                FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
                u64::from(write.contains_integer_token),
            )?,
            _ => output.extend_from_slice(
                source
                    .get(field.start..field.end)
                    .ok_or_else(DecodeError::invalid)?,
            ),
        }
    }
    Ok(())
}

fn emit_condition_canonical(
    output: &mut Vec<u8>,
    write: CustomConditionWrite<'_>,
) -> Result<(), DecodeError> {
    emit_varint_field(
        output,
        CONDITION_TYPE_FIELD,
        u64::from(write.condition_type),
    )?;
    if let Some(value) = write.condition_value {
        emit_fixed32_field(output, CONDITION_VALUE_FIELD, value.to_bits())?;
    }
    emit_nested_format_field(output, CONDITION_FORMAT_FIELD, write.condition_format)?;
    if let Some(value) = write.condition_value_dbl {
        emit_fixed64_field(output, CONDITION_VALUE_DBL_FIELD, value.to_bits())?;
    }
    Ok(())
}

fn emit_condition_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    write: CustomConditionWrite<'_>,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        match field.number {
            CONDITION_TYPE_FIELD => emit_varint_field(
                output,
                CONDITION_TYPE_FIELD,
                u64::from(write.condition_type),
            )?,
            CONDITION_VALUE_FIELD => {
                let value = write.condition_value.ok_or_else(DecodeError::invalid)?;
                emit_fixed32_field(output, CONDITION_VALUE_FIELD, value.to_bits())?;
            },
            CONDITION_FORMAT_FIELD => emit_nested_format_rewrite(
                output,
                field.payload.ok_or_else(DecodeError::invalid)?,
                write.condition_format,
            )?,
            CONDITION_VALUE_DBL_FIELD => {
                let value = write.condition_value_dbl.ok_or_else(DecodeError::invalid)?;
                emit_fixed64_field(output, CONDITION_VALUE_DBL_FIELD, value.to_bits())?;
            },
            _ => output.extend_from_slice(
                source
                    .get(field.start..field.end)
                    .ok_or_else(DecodeError::invalid)?,
            ),
        }
    }
    Ok(())
}

fn emit_key(output: &mut Vec<u8>, number: u32, wire: u8) -> Result<(), DecodeError> {
    emit_varint(output, (u64::from(number) << 3) | u64::from(wire));
    Ok(())
}

fn emit_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn emit_varint_field(output: &mut Vec<u8>, number: u32, value: u64) -> Result<(), DecodeError> {
    emit_key(output, number, 0)?;
    emit_varint(output, value);
    Ok(())
}

fn emit_length_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) -> Result<(), DecodeError> {
    emit_key(output, number, 2)?;
    emit_varint(
        output,
        u64::try_from(payload.len()).map_err(|_| DecodeError::invalid())?,
    );
    output.extend_from_slice(payload);
    Ok(())
}

fn emit_fixed32_field(output: &mut Vec<u8>, number: u32, value: u32) -> Result<(), DecodeError> {
    emit_key(output, number, 5)?;
    output.extend_from_slice(&value.to_le_bytes());
    Ok(())
}

fn emit_fixed64_field(output: &mut Vec<u8>, number: u32, value: u64) -> Result<(), DecodeError> {
    emit_key(output, number, 1)?;
    output.extend_from_slice(&value.to_le_bytes());
    Ok(())
}
