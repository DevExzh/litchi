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
    FormatStructWrite, LIST_CUSTOM_FORMATS_FIELD, LIST_UUIDS_FIELD, MAX_FIELD_NUMBER,
    UUID_LOWER_FIELD, UUID_UPPER_FIELD, Uuid, next_raw_field,
};

pub(super) fn format_struct_canonical_fields() -> usize {
    16
}

pub(super) fn custom_format_canonical_len(
    write: CustomFormatWrite<'_, '_>,
) -> Result<usize, DecodeError> {
    let mut length = length_field_len(ARCHIVE_NAME_FIELD, write.name.as_bytes())?;
    length = length
        .checked_add(varint_field_len(
            ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD,
            u64::from(write.format_type_pre_bnc),
        )?)
        .ok_or_else(DecodeError::invalid)?;
    let default_length = format_struct_canonical_len(write.default_format)?;
    length = length
        .checked_add(nested_field_len(
            ARCHIVE_DEFAULT_FORMAT_FIELD,
            default_length,
        )?)
        .ok_or_else(DecodeError::invalid)?;
    for condition in write.conditions {
        let condition_length = condition_canonical_len(*condition)?;
        length = length
            .checked_add(nested_field_len(
                ARCHIVE_CONDITIONS_FIELD,
                condition_length,
            )?)
            .ok_or_else(DecodeError::invalid)?;
    }
    length
        .checked_add(varint_field_len(
            ARCHIVE_FORMAT_TYPE_FIELD,
            u64::from(write.format_type),
        )?)
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn custom_format_rewrite_len(
    source: &[u8],
    write: CustomFormatWrite<'_, '_>,
) -> Result<usize, DecodeError> {
    let mut cursor = 0usize;
    let mut length = 0usize;
    let mut condition = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        let field_len = match field.number {
            ARCHIVE_NAME_FIELD => length_field_len(ARCHIVE_NAME_FIELD, write.name.as_bytes())?,
            ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD => varint_field_len(
                ARCHIVE_FORMAT_TYPE_PRE_BNC_FIELD,
                u64::from(write.format_type_pre_bnc),
            )?,
            ARCHIVE_DEFAULT_FORMAT_FIELD => nested_field_len(
                ARCHIVE_DEFAULT_FORMAT_FIELD,
                format_struct_rewrite_len(
                    field.payload.ok_or_else(DecodeError::invalid)?,
                    write.default_format,
                )?,
            )?,
            ARCHIVE_CONDITIONS_FIELD => {
                let current = write
                    .conditions
                    .get(condition)
                    .ok_or_else(DecodeError::invalid)?;
                condition += 1;
                nested_field_len(
                    ARCHIVE_CONDITIONS_FIELD,
                    condition_rewrite_len(
                        field.payload.ok_or_else(DecodeError::invalid)?,
                        *current,
                    )?,
                )?
            },
            ARCHIVE_FORMAT_TYPE_FIELD => {
                varint_field_len(ARCHIVE_FORMAT_TYPE_FIELD, u64::from(write.format_type))?
            },
            _ => field
                .end
                .checked_sub(field.start)
                .ok_or_else(DecodeError::invalid)?,
        };
        length = length
            .checked_add(field_len)
            .ok_or_else(DecodeError::invalid)?;
    }
    if condition != write.conditions.len() {
        return Err(DecodeError::invalid());
    }
    Ok(length)
}

pub(super) fn custom_format_list_canonical_len(
    write: CustomFormatListWrite<'_, '_>,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    for uuid in write.uuids {
        let uuid_length = uuid_canonical_len(*uuid)?;
        length = length
            .checked_add(nested_field_len(LIST_UUIDS_FIELD, uuid_length)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    for custom_format in write.custom_formats {
        let format_length = custom_format_canonical_len(*custom_format)?;
        length = length
            .checked_add(nested_field_len(LIST_CUSTOM_FORMATS_FIELD, format_length)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok(length)
}

pub(super) fn custom_format_list_rewrite_len(
    source: &[u8],
    write: CustomFormatListWrite<'_, '_>,
) -> Result<usize, DecodeError> {
    let mut cursor = 0usize;
    let mut length = 0usize;
    let mut uuid = 0usize;
    let mut format = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        let field_len = match field.number {
            LIST_UUIDS_FIELD => {
                let value = *write.uuids.get(uuid).ok_or_else(DecodeError::invalid)?;
                uuid += 1;
                nested_field_len(LIST_UUIDS_FIELD, uuid_canonical_len(value)?)?
            },
            LIST_CUSTOM_FORMATS_FIELD => {
                let value = *write
                    .custom_formats
                    .get(format)
                    .ok_or_else(DecodeError::invalid)?;
                format += 1;
                nested_field_len(
                    LIST_CUSTOM_FORMATS_FIELD,
                    custom_format_rewrite_len(
                        field.payload.ok_or_else(DecodeError::invalid)?,
                        value,
                    )?,
                )?
            },
            _ => field
                .end
                .checked_sub(field.start)
                .ok_or_else(DecodeError::invalid)?,
        };
        length = length
            .checked_add(field_len)
            .ok_or_else(DecodeError::invalid)?;
    }
    if uuid != write.uuids.len() || format != write.custom_formats.len() {
        return Err(DecodeError::invalid());
    }
    Ok(length)
}

pub(super) fn format_struct_canonical_len(
    write: FormatStructWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut length = varint_field_len(FORMAT_TYPE_FIELD, u64::from(write.format_type))?;
    for (number, value) in [
        (
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
            u64::from(write.show_thousands_separator),
        ),
        (
            FORMAT_USE_ACCOUNTING_STYLE_FIELD,
            u64::from(write.use_accounting_style),
        ),
        (
            FORMAT_FRACTION_ACCURACY_FIELD,
            u64::from(write.fraction_accuracy),
        ),
        (
            FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
            u64::from(write.requires_fraction_replacement),
        ),
        (FORMAT_DECIMAL_WIDTH_FIELD, u64::from(write.decimal_width)),
        (
            FORMAT_MIN_INTEGER_WIDTH_FIELD,
            u64::from(write.min_integer_width),
        ),
        (
            FORMAT_NONSPACE_INTEGER_DIGITS_FIELD,
            u64::from(write.num_nonspace_integer_digits),
        ),
        (
            FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
            u64::from(write.num_nonspace_decimal_digits),
        ),
        (
            FORMAT_INDEX_FROM_RIGHT_FIELD,
            u64::from(write.index_from_right_last_integer),
        ),
        (
            FORMAT_HASH_DECIMAL_DIGITS_FIELD,
            u64::from(write.num_hash_decimal_digits),
        ),
        (
            FORMAT_TOTAL_DECIMAL_DIGITS_FIELD,
            u64::from(write.total_num_decimal_digits),
        ),
        (FORMAT_IS_COMPLEX_FIELD, u64::from(write.is_complex)),
        (
            FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
            u64::from(write.contains_integer_token),
        ),
    ] {
        length = length
            .checked_add(varint_field_len(number, value)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    length = length
        .checked_add(length_field_len(
            FORMAT_CUSTOM_FORMAT_STRING_FIELD,
            write.custom_format_string.as_bytes(),
        )?)
        .ok_or_else(DecodeError::invalid)?;
    length = length
        .checked_add(fixed64_field_len(FORMAT_SCALE_FACTOR_FIELD))
        .ok_or_else(DecodeError::invalid)?;
    Ok(length)
}

pub(super) fn format_struct_rewrite_len(
    source: &[u8],
    write: FormatStructWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut cursor = 0usize;
    let mut length = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        let value = match field.number {
            FORMAT_TYPE_FIELD => varint_field_len(FORMAT_TYPE_FIELD, u64::from(write.format_type))?,
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => varint_field_len(
                FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
                u64::from(write.show_thousands_separator),
            )?,
            FORMAT_USE_ACCOUNTING_STYLE_FIELD => varint_field_len(
                FORMAT_USE_ACCOUNTING_STYLE_FIELD,
                u64::from(write.use_accounting_style),
            )?,
            FORMAT_FRACTION_ACCURACY_FIELD => varint_field_len(
                FORMAT_FRACTION_ACCURACY_FIELD,
                u64::from(write.fraction_accuracy),
            )?,
            FORMAT_CUSTOM_FORMAT_STRING_FIELD => length_field_len(
                FORMAT_CUSTOM_FORMAT_STRING_FIELD,
                write.custom_format_string.as_bytes(),
            )?,
            FORMAT_SCALE_FACTOR_FIELD => fixed64_field_len(FORMAT_SCALE_FACTOR_FIELD),
            FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD => varint_field_len(
                FORMAT_REQUIRES_FRACTION_REPLACEMENT_FIELD,
                u64::from(write.requires_fraction_replacement),
            )?,
            FORMAT_DECIMAL_WIDTH_FIELD => {
                varint_field_len(FORMAT_DECIMAL_WIDTH_FIELD, u64::from(write.decimal_width))?
            },
            FORMAT_MIN_INTEGER_WIDTH_FIELD => varint_field_len(
                FORMAT_MIN_INTEGER_WIDTH_FIELD,
                u64::from(write.min_integer_width),
            )?,
            FORMAT_NONSPACE_INTEGER_DIGITS_FIELD => varint_field_len(
                FORMAT_NONSPACE_INTEGER_DIGITS_FIELD,
                u64::from(write.num_nonspace_integer_digits),
            )?,
            FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD => varint_field_len(
                FORMAT_NONSPACE_DECIMAL_DIGITS_FIELD,
                u64::from(write.num_nonspace_decimal_digits),
            )?,
            FORMAT_INDEX_FROM_RIGHT_FIELD => varint_field_len(
                FORMAT_INDEX_FROM_RIGHT_FIELD,
                u64::from(write.index_from_right_last_integer),
            )?,
            FORMAT_HASH_DECIMAL_DIGITS_FIELD => varint_field_len(
                FORMAT_HASH_DECIMAL_DIGITS_FIELD,
                u64::from(write.num_hash_decimal_digits),
            )?,
            FORMAT_TOTAL_DECIMAL_DIGITS_FIELD => varint_field_len(
                FORMAT_TOTAL_DECIMAL_DIGITS_FIELD,
                u64::from(write.total_num_decimal_digits),
            )?,
            FORMAT_IS_COMPLEX_FIELD => {
                varint_field_len(FORMAT_IS_COMPLEX_FIELD, u64::from(write.is_complex))?
            },
            FORMAT_CONTAINS_INTEGER_TOKEN_FIELD => varint_field_len(
                FORMAT_CONTAINS_INTEGER_TOKEN_FIELD,
                u64::from(write.contains_integer_token),
            )?,
            _ => field
                .end
                .checked_sub(field.start)
                .ok_or_else(DecodeError::invalid)?,
        };
        length = length.checked_add(value).ok_or_else(DecodeError::invalid)?;
    }
    Ok(length)
}

pub(super) fn condition_canonical_len(
    write: CustomConditionWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut length = varint_field_len(CONDITION_TYPE_FIELD, u64::from(write.condition_type))?;
    if let Some(value) = write.condition_value {
        length = length
            .checked_add(fixed32_field_len(CONDITION_VALUE_FIELD))
            .ok_or_else(DecodeError::invalid)?;
        let _ = value;
    }
    let format_length = format_struct_canonical_len(write.condition_format)?;
    length = length
        .checked_add(nested_field_len(CONDITION_FORMAT_FIELD, format_length)?)
        .ok_or_else(DecodeError::invalid)?;
    if write.condition_value_dbl.is_some() {
        length = length
            .checked_add(fixed64_field_len(CONDITION_VALUE_DBL_FIELD))
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok(length)
}

pub(super) fn condition_rewrite_len(
    source: &[u8],
    write: CustomConditionWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut cursor = 0usize;
    let mut length = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        let value = match field.number {
            CONDITION_TYPE_FIELD => {
                varint_field_len(CONDITION_TYPE_FIELD, u64::from(write.condition_type))?
            },
            CONDITION_VALUE_FIELD => fixed32_field_len(CONDITION_VALUE_FIELD),
            CONDITION_FORMAT_FIELD => nested_field_len(
                CONDITION_FORMAT_FIELD,
                format_struct_rewrite_len(
                    field.payload.ok_or_else(DecodeError::invalid)?,
                    write.condition_format,
                )?,
            )?,
            CONDITION_VALUE_DBL_FIELD => fixed64_field_len(CONDITION_VALUE_DBL_FIELD),
            _ => field
                .end
                .checked_sub(field.start)
                .ok_or_else(DecodeError::invalid)?,
        };
        length = length.checked_add(value).ok_or_else(DecodeError::invalid)?;
    }
    Ok(length)
}

pub(super) fn uuid_canonical_len(uuid: Uuid) -> Result<usize, DecodeError> {
    varint_field_len(UUID_LOWER_FIELD, uuid.lower).and_then(|length| {
        varint_field_len(UUID_UPPER_FIELD, uuid.upper)
            .and_then(|second| length.checked_add(second).ok_or_else(DecodeError::invalid))
    })
}

fn nested_field_len(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let key = key_len(number)?;
    let length = varint_len_usize(payload_len)?;
    key.checked_add(length)
        .and_then(|value| value.checked_add(payload_len))
        .ok_or_else(DecodeError::invalid)
}

fn length_field_len(number: u32, payload: &[u8]) -> Result<usize, DecodeError> {
    nested_field_len(number, payload.len())
}

fn varint_field_len(number: u32, value: u64) -> Result<usize, DecodeError> {
    key_len(number)?
        .checked_add(varint_len(value))
        .ok_or_else(DecodeError::invalid)
}

const fn fixed32_field_len(number: u32) -> usize {
    // All selected field numbers fit in a one-byte key; keep the generic
    // helper arithmetic explicit for future extension fields.
    if number < 16 { 5 } else { 6 }
}

fn fixed64_field_len(number: u32) -> usize {
    key_len(number).unwrap_or(usize::MAX).saturating_add(8)
}

fn key_len(number: u32) -> Result<usize, DecodeError> {
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    Ok(varint_len(u64::from(number) << 3))
}

pub(super) const fn varint_len(value: u64) -> usize {
    if value < (1u64 << 7) {
        1
    } else if value < (1u64 << 14) {
        2
    } else if value < (1u64 << 21) {
        3
    } else if value < (1u64 << 28) {
        4
    } else if value < (1u64 << 35) {
        5
    } else if value < (1u64 << 42) {
        6
    } else if value < (1u64 << 49) {
        7
    } else if value < (1u64 << 56) {
        8
    } else if value < (1u64 << 63) {
        9
    } else {
        10
    }
}

fn varint_len_usize(value: usize) -> Result<usize, DecodeError> {
    Ok(varint_len(
        u64::try_from(value).map_err(|_| DecodeError::invalid())?,
    ))
}
