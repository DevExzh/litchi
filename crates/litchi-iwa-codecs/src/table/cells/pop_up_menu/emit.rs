use super::{
    CELL_SPEC_FIRST_FIELD, CELL_SPEC_INTERACTION_FIELD, CELL_SPEC_MODEL_FIELD,
    CELL_VALUE_STRING_FIELD, CELL_VALUE_TYPE_FIELD, CHECKBOX_INTERACTION_TYPE, ControlFormatWrite,
    DecodeError, DecodeLimit, FORMAT_BASE_FIELD, FORMAT_BASE_PLACES_FIELD,
    FORMAT_BASE_USE_MINUS_SIGN_FIELD, FORMAT_CURRENCY_CODE_FIELD, FORMAT_DATE_TIME_FORMAT_FIELD,
    FORMAT_DECIMAL_PLACES_FIELD, FORMAT_DURATION_STYLE_FIELD, FORMAT_DURATION_UNIT_LARGEST_FIELD,
    FORMAT_DURATION_UNIT_SMALLEST_FIELD, FORMAT_FRACTION_ACCURACY_FIELD,
    FORMAT_NEGATIVE_STYLE_FIELD, FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
    FORMAT_SUPPRESS_DATE_FORMAT_FIELD, FORMAT_SUPPRESS_TIME_FORMAT_FIELD, FORMAT_TYPE_FIELD,
    FORMAT_TYPE_TEXT, FORMAT_USE_ACCOUNTING_STYLE_FIELD, POPUP_INTERACTION_TYPE, POPUP_ITEM_FIELD,
    REFERENCE_IDENTIFIER_FIELD, SLIDER_INTERACTION_TYPE, STAR_RATING_INTERACTION_TYPE,
    STEPPER_INTERACTION_TYPE, STRING_CASE_SENSITIVE_REGEX_FIELD, STRING_EXPLICIT_FIELD,
    STRING_FORMAT_FIELD, STRING_REGEX_FIELD, STRING_TYPE, STRING_VALUE_FIELD, emit_fixed64_field,
    emit_len_field, emit_len_field_header, emit_varint_field, encoded_varint_len,
};

pub(super) fn validate_text(text: &str, maximum: usize) -> Result<(), DecodeError> {
    if text.len() > maximum || text.chars().any(char::is_control) {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: text.len(),
            maximum,
        }));
    }
    Ok(())
}

pub(super) fn validate_control_format_write(
    write: ControlFormatWrite<'_>,
    max_text_bytes: usize,
) -> Result<(), DecodeError> {
    if !matches!(write.format_type, 256..=263 | 267..=269) {
        return Err(DecodeError::invalid());
    }
    if let Some(value) = write.currency_code {
        validate_text(value, max_text_bytes)?;
    }
    if let Some(value) = write.date_time_format {
        validate_text(value, max_text_bytes)?;
    }
    if matches!(write.format_type, 263 | 267)
        && (write.decimal_places.is_some()
            || write.currency_code.is_some()
            || write.negative_style.is_some()
            || write.show_thousands_separator.is_some()
            || write.use_accounting_style.is_some()
            || write.duration_style.is_some()
            || write.base.is_some()
            || write.base_places.is_some()
            || write.base_use_minus_sign.is_some()
            || write.fraction_accuracy.is_some()
            || write.suppress_date_format.is_some()
            || write.suppress_time_format.is_some()
            || write.date_time_format.is_some()
            || write.duration_unit_largest.is_some()
            || write.duration_unit_smallest.is_some())
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn control_format_field_count(write: ControlFormatWrite<'_>) -> usize {
    1usize
        + usize::from(write.decimal_places.is_some())
        + usize::from(write.currency_code.is_some())
        + usize::from(write.negative_style.is_some())
        + usize::from(write.show_thousands_separator.is_some())
        + usize::from(write.use_accounting_style.is_some())
        + usize::from(write.duration_style.is_some())
        + usize::from(write.base.is_some())
        + usize::from(write.base_places.is_some())
        + usize::from(write.base_use_minus_sign.is_some())
        + usize::from(write.fraction_accuracy.is_some())
        + usize::from(write.suppress_date_format.is_some())
        + usize::from(write.suppress_time_format.is_some())
        + usize::from(write.date_time_format.is_some())
        + usize::from(write.duration_unit_largest.is_some())
        + usize::from(write.duration_unit_smallest.is_some())
}

pub(super) fn control_format_text_bytes(
    write: ControlFormatWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    if let Some(value) = write.currency_code {
        total = total
            .checked_add(value.len())
            .ok_or_else(DecodeError::invalid)?;
    }
    if let Some(value) = write.date_time_format {
        total = total
            .checked_add(value.len())
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok(total)
}

pub(super) fn control_format_output_len(
    write: ControlFormatWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    add_control_format_varint_len(&mut length, FORMAT_TYPE_FIELD, u64::from(write.format_type))?;
    if let Some(value) = write.decimal_places {
        add_control_format_varint_len(&mut length, FORMAT_DECIMAL_PLACES_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.currency_code {
        add_control_format_string_len(&mut length, FORMAT_CURRENCY_CODE_FIELD, value)?;
    }
    if let Some(value) = write.negative_style {
        add_control_format_varint_len(&mut length, FORMAT_NEGATIVE_STYLE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.show_thousands_separator {
        add_control_format_varint_len(
            &mut length,
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.use_accounting_style {
        add_control_format_varint_len(
            &mut length,
            FORMAT_USE_ACCOUNTING_STYLE_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.duration_style {
        add_control_format_varint_len(&mut length, FORMAT_DURATION_STYLE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base {
        add_control_format_varint_len(&mut length, FORMAT_BASE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base_places {
        add_control_format_varint_len(&mut length, FORMAT_BASE_PLACES_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base_use_minus_sign {
        add_control_format_varint_len(
            &mut length,
            FORMAT_BASE_USE_MINUS_SIGN_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.fraction_accuracy {
        add_control_format_varint_len(
            &mut length,
            FORMAT_FRACTION_ACCURACY_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.suppress_date_format {
        add_control_format_varint_len(
            &mut length,
            FORMAT_SUPPRESS_DATE_FORMAT_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.suppress_time_format {
        add_control_format_varint_len(
            &mut length,
            FORMAT_SUPPRESS_TIME_FORMAT_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.date_time_format {
        add_control_format_string_len(&mut length, FORMAT_DATE_TIME_FORMAT_FIELD, value)?;
    }
    if let Some(value) = write.duration_unit_largest {
        add_control_format_varint_len(
            &mut length,
            FORMAT_DURATION_UNIT_LARGEST_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.duration_unit_smallest {
        add_control_format_varint_len(
            &mut length,
            FORMAT_DURATION_UNIT_SMALLEST_FIELD,
            u64::from(value),
        )?;
    }
    Ok(length)
}

fn add_control_format_varint_len(
    length: &mut usize,
    field: u32,
    value: u64,
) -> Result<(), DecodeError> {
    *length = length
        .checked_add(encoded_varint_len(u64::from(field) << 3))
        .and_then(|length| length.checked_add(encoded_varint_len(value)))
        .ok_or_else(DecodeError::invalid)?;
    Ok(())
}

fn add_control_format_string_len(
    length: &mut usize,
    field: u32,
    value: &str,
) -> Result<(), DecodeError> {
    *length = length
        .checked_add(length_field_len(field, value.len())?)
        .ok_or_else(DecodeError::invalid)?;
    Ok(())
}

pub(super) fn validate_control_cell_spec_values(
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
) -> Result<(), DecodeError> {
    if !matches!(
        interaction_type,
        STEPPER_INTERACTION_TYPE
            | SLIDER_INTERACTION_TYPE
            | STAR_RATING_INTERACTION_TYPE
            | CHECKBOX_INTERACTION_TYPE
    ) {
        return Err(DecodeError::invalid());
    }
    let requires_range = matches!(
        interaction_type,
        STEPPER_INTERACTION_TYPE | SLIDER_INTERACTION_TYPE | STAR_RATING_INTERACTION_TYPE
    );
    if requires_range {
        let (Some(min), Some(max), Some(inc)) =
            (range_control_min, range_control_max, range_control_inc)
        else {
            return Err(DecodeError::invalid());
        };
        if !min.is_finite()
            || !max.is_finite()
            || !inc.is_finite()
            || min >= max
            || inc <= 0.0
            || !((max - min) / inc).is_finite()
        {
            return Err(DecodeError::invalid());
        }
        if interaction_type == STAR_RATING_INTERACTION_TYPE
            && (min != 0.0 || max != 5.0 || inc != 1.0)
        {
            return Err(DecodeError::invalid());
        }
    } else if range_control_min.is_some()
        || range_control_max.is_some()
        || range_control_inc.is_some()
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn control_cell_spec_output_len(
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
) -> Result<usize, DecodeError> {
    validate_control_cell_spec_values(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
    )?;
    let mut length = 1usize
        .checked_add(encoded_varint_len(u64::from(interaction_type)))
        .ok_or_else(DecodeError::invalid)?;
    if matches!(
        interaction_type,
        STEPPER_INTERACTION_TYPE | SLIDER_INTERACTION_TYPE | STAR_RATING_INTERACTION_TYPE
    ) {
        for field in 3u32..=5 {
            length = length
                .checked_add(encoded_varint_len((u64::from(field) << 3) | 1))
                .and_then(|value| value.checked_add(8))
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    Ok(length)
}

pub(super) fn popup_model_output_len(items: &[&str]) -> Result<usize, DecodeError> {
    let nil_cell = 2usize;
    let nil_outer = length_field_len(POPUP_ITEM_FIELD, nil_cell)?;
    let mut length = nil_outer;
    for text in items {
        let format_payload_len = 1usize
            .checked_add(encoded_varint_len(FORMAT_TYPE_TEXT))
            .ok_or_else(DecodeError::invalid)?;
        let string_len = length_field_len(STRING_VALUE_FIELD, text.len())?
            .checked_add(length_field_len(STRING_FORMAT_FIELD, format_payload_len)?)
            .and_then(|value| value.checked_add(2 + 2 + 2))
            .ok_or_else(DecodeError::invalid)?;
        let cell_len = 2usize
            .checked_add(length_field_len(CELL_VALUE_STRING_FIELD, string_len)?)
            .ok_or_else(DecodeError::invalid)?;
        length = length
            .checked_add(length_field_len(POPUP_ITEM_FIELD, cell_len)?)
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok(length)
}

pub(super) fn popup_model_work_bytes(items: &[&str]) -> Result<usize, DecodeError> {
    let mut nested = 4usize; // nil payload + one Buffa parity scan
    for text in items {
        let string_len = 1usize
            .checked_add(encoded_varint_len(
                u64::try_from(text.len()).map_err(|_| DecodeError::invalid())?,
            ))
            .and_then(|value| value.checked_add(text.len()))
            .and_then(|value| value.checked_add(5 + 2 + 2 + 2))
            .ok_or_else(DecodeError::invalid)?;
        let cell_len = 2usize
            .checked_add(
                1 + encoded_varint_len(
                    u64::try_from(string_len).map_err(|_| DecodeError::invalid())?,
                ) + string_len,
            )
            .ok_or_else(DecodeError::invalid)?;
        nested = nested
            .checked_add(cell_len)
            .and_then(|value| value.checked_add(string_len))
            .and_then(|value| value.checked_add(3))
            .and_then(|value| value.checked_add(cell_len))
            .and_then(|value| value.checked_add(string_len))
            .ok_or_else(DecodeError::invalid)?;
    }
    popup_model_output_len(items)?
        .checked_add(nested)
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn cell_spec_output_len(model_identifier: u64) -> Result<usize, DecodeError> {
    let reference_len = 1usize
        .checked_add(encoded_varint_len(model_identifier))
        .ok_or_else(DecodeError::invalid)?;
    2usize
        .checked_add(length_field_len(CELL_SPEC_MODEL_FIELD, reference_len)?)
        .and_then(|value| value.checked_add(2))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn length_field_len(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let key = encoded_varint_len(u64::from(number) << 3);
    let payload =
        encoded_varint_len(u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?);
    key.checked_add(payload)
        .and_then(|value| value.checked_add(payload_len))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn emit_popup_model(output: &mut Vec<u8>, items: &[&str]) -> Result<(), DecodeError> {
    emit_len_field(output, POPUP_ITEM_FIELD, &[0x08, 0x01])?;
    for text in items {
        let string_len = 1usize
            .checked_add(encoded_varint_len(
                u64::try_from(text.len()).map_err(|_| DecodeError::invalid())?,
            ))
            .and_then(|value| value.checked_add(text.len()))
            .and_then(|value| value.checked_add(5 + 2 + 2 + 2))
            .ok_or_else(DecodeError::invalid)?;
        let cell_len = 2usize
            .checked_add(
                1 + encoded_varint_len(
                    u64::try_from(string_len).map_err(|_| DecodeError::invalid())?,
                ) + string_len,
            )
            .ok_or_else(DecodeError::invalid)?;
        emit_len_field_header(output, POPUP_ITEM_FIELD, cell_len)?;
        emit_varint_field(output, CELL_VALUE_TYPE_FIELD, STRING_TYPE)?;
        emit_len_field_header(output, CELL_VALUE_STRING_FIELD, string_len)?;
        emit_len_field(output, STRING_VALUE_FIELD, text.as_bytes())?;
        emit_len_field(output, STRING_FORMAT_FIELD, &[0x08, 0x84, 0x02])?;
        emit_varint_field(output, STRING_EXPLICIT_FIELD, 0)?;
        emit_varint_field(output, STRING_REGEX_FIELD, 0)?;
        emit_varint_field(output, STRING_CASE_SENSITIVE_REGEX_FIELD, 0)?;
    }
    Ok(())
}

pub(super) fn emit_cell_spec(
    output: &mut Vec<u8>,
    model_identifier: u64,
    starts_with_first: bool,
) -> Result<(), DecodeError> {
    emit_varint_field(
        output,
        CELL_SPEC_INTERACTION_FIELD,
        u64::from(POPUP_INTERACTION_TYPE),
    )?;
    let reference_len = 1usize
        .checked_add(encoded_varint_len(model_identifier))
        .ok_or_else(DecodeError::invalid)?;
    emit_len_field_header(output, CELL_SPEC_MODEL_FIELD, reference_len)?;
    emit_varint_field(output, REFERENCE_IDENTIFIER_FIELD, model_identifier)?;
    emit_varint_field(output, CELL_SPEC_FIRST_FIELD, u64::from(starts_with_first))?;
    Ok(())
}

pub(super) fn emit_control_cell_spec(
    output: &mut Vec<u8>,
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
) -> Result<(), DecodeError> {
    validate_control_cell_spec_values(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
    )?;
    emit_varint_field(
        output,
        CELL_SPEC_INTERACTION_FIELD,
        u64::from(interaction_type),
    )?;
    if matches!(
        interaction_type,
        STEPPER_INTERACTION_TYPE | SLIDER_INTERACTION_TYPE | STAR_RATING_INTERACTION_TYPE
    ) {
        emit_fixed64_field(
            output,
            3,
            range_control_min.ok_or_else(DecodeError::invalid)?,
        )?;
        emit_fixed64_field(
            output,
            4,
            range_control_max.ok_or_else(DecodeError::invalid)?,
        )?;
        emit_fixed64_field(
            output,
            5,
            range_control_inc.ok_or_else(DecodeError::invalid)?,
        )?;
    }
    Ok(())
}

pub(super) fn emit_control_format(
    output: &mut Vec<u8>,
    write: ControlFormatWrite<'_>,
) -> Result<(), DecodeError> {
    validate_control_format_write(write, usize::MAX)?;
    emit_varint_field(output, FORMAT_TYPE_FIELD, u64::from(write.format_type))?;
    if let Some(value) = write.decimal_places {
        emit_varint_field(output, FORMAT_DECIMAL_PLACES_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.currency_code {
        emit_len_field(output, FORMAT_CURRENCY_CODE_FIELD, value.as_bytes())?;
    }
    if let Some(value) = write.negative_style {
        emit_varint_field(output, FORMAT_NEGATIVE_STYLE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.show_thousands_separator {
        emit_varint_field(
            output,
            FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
            u64::from(value),
        )?;
    }
    if let Some(value) = write.use_accounting_style {
        emit_varint_field(output, FORMAT_USE_ACCOUNTING_STYLE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.duration_style {
        emit_varint_field(output, FORMAT_DURATION_STYLE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base {
        emit_varint_field(output, FORMAT_BASE_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base_places {
        emit_varint_field(output, FORMAT_BASE_PLACES_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.base_use_minus_sign {
        emit_varint_field(output, FORMAT_BASE_USE_MINUS_SIGN_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.fraction_accuracy {
        emit_varint_field(output, FORMAT_FRACTION_ACCURACY_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.suppress_date_format {
        emit_varint_field(output, FORMAT_SUPPRESS_DATE_FORMAT_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.suppress_time_format {
        emit_varint_field(output, FORMAT_SUPPRESS_TIME_FORMAT_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.date_time_format {
        emit_len_field(output, FORMAT_DATE_TIME_FORMAT_FIELD, value.as_bytes())?;
    }
    if let Some(value) = write.duration_unit_largest {
        emit_varint_field(output, FORMAT_DURATION_UNIT_LARGEST_FIELD, u64::from(value))?;
    }
    if let Some(value) = write.duration_unit_smallest {
        emit_varint_field(
            output,
            FORMAT_DURATION_UNIT_SMALLEST_FIELD,
            u64::from(value),
        )?;
    }
    Ok(())
}
