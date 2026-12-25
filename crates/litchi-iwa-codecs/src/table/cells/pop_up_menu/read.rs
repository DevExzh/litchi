use super::{
    Budget, BuffaDecodeOptions, CELL_SPEC_DEPRECATED_LABEL_FIELD, CELL_SPEC_FIRST_FIELD,
    CELL_SPEC_FORMULA_FIELD, CELL_SPEC_INTERACTION_FIELD, CELL_SPEC_MODEL_FIELD,
    CELL_VALUE_STRING_FIELD, CELL_VALUE_TYPE_FIELD, CellSpecSnapshot, ControlCellSpecSnapshot,
    ControlFormatSnapshot, DecodeError, DecodeOptions, FORMAT_BASE_FIELD, FORMAT_BASE_PLACES_FIELD,
    FORMAT_BASE_USE_MINUS_SIGN_FIELD, FORMAT_CONTROL_FORMAT_TYPE_FIELD,
    FORMAT_CONTROL_INCREMENT_FIELD, FORMAT_CONTROL_MAXIMUM_FIELD, FORMAT_CONTROL_MINIMUM_FIELD,
    FORMAT_CURRENCY_CODE_FIELD, FORMAT_DATE_TIME_FORMAT_FIELD, FORMAT_DECIMAL_PLACES_FIELD,
    FORMAT_DURATION_STYLE_FIELD, FORMAT_DURATION_UNIT_LARGEST_FIELD,
    FORMAT_DURATION_UNIT_SMALLEST_FIELD, FORMAT_FRACTION_ACCURACY_FIELD,
    FORMAT_NEGATIVE_STYLE_FIELD, FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
    FORMAT_SLIDER_ORIENTATION_FIELD, FORMAT_SLIDER_POSITION_FIELD,
    FORMAT_SUPPRESS_DATE_FORMAT_FIELD, FORMAT_SUPPRESS_TIME_FORMAT_FIELD, FORMAT_TYPE_FIELD,
    FORMAT_TYPE_TEXT, FORMAT_USE_ACCOUNTING_STYLE_FIELD, Field, NIL_TYPE,
    POPUP_DEPRECATED_ITEM_FIELD, POPUP_INTERACTION_TYPE, POPUP_ITEM_FIELD, PopUpMenuItem,
    PopUpMenuModelSnapshot, PopUpMenuVisitor, REFERENCE_EXTERNAL_FIELD, REFERENCE_IDENTIFIER_FIELD,
    REFERENCE_TYPE_FIELD, ReferenceSnapshot, SLIDER_INTERACTION_TYPE, STAR_RATING_INTERACTION_TYPE,
    STEPPER_INTERACTION_TYPE, STRING_CASE_SENSITIVE_REGEX_FIELD, STRING_EXPLICIT_FIELD,
    STRING_FORMAT_FIELD, STRING_IMPLICIT_FIELD, STRING_REGEX_FIELD, STRING_TYPE,
    STRING_VALUE_FIELD, parse_one_field_limited, str,
};
use litchi_iwa_protos::buffa_numbers_table_cell_pop_up_menu_generated::LitchiIwaNumbersTableCellPopUpMenuProjection as projection;

pub(super) fn buffa_cell_spec_parity(
    source: &[u8],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let options = budget.options;
    let _: projection::CellSpecArchiveLazyView<'_> = BuffaDecodeOptions::new()
        .with_max_message_size(options.max_message_bytes)
        .with_unknown_field_limit(options.max_fields)
        .with_element_memory_limit(crate::lazy_view_element_memory_limit(
            options.max_message_bytes,
        ))
        .with_recursion_limit(options.recursion_limit)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    budget.work(source.len())?;
    Ok(())
}

fn buffa_cell_value_parity(source: &[u8], budget: &mut Budget) -> Result<(), DecodeError> {
    let options = budget.options;
    let _: projection::CellValueArchiveLazyView<'_> = BuffaDecodeOptions::new()
        .with_max_message_size(options.max_message_bytes)
        .with_unknown_field_limit(options.max_fields)
        .with_element_memory_limit(crate::lazy_view_element_memory_limit(
            options.max_message_bytes,
        ))
        .with_recursion_limit(options.recursion_limit)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    budget.work(source.len())?;
    Ok(())
}

fn buffa_string_value_parity(source: &[u8], budget: &mut Budget) -> Result<(), DecodeError> {
    let options = budget.options;
    let _: projection::StringCellValueArchiveLazyView<'_> = BuffaDecodeOptions::new()
        .with_max_message_size(options.max_message_bytes)
        .with_unknown_field_limit(options.max_fields)
        .with_element_memory_limit(crate::lazy_view_element_memory_limit(
            options.max_message_bytes,
        ))
        .with_recursion_limit(options.recursion_limit)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    budget.work(source.len())?;
    Ok(())
}

pub(super) fn parse_popup_model_with_visitor<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    mut visitor: Option<&mut dyn PopUpMenuVisitor>,
) -> Result<PopUpMenuModelSnapshot<'source>, DecodeError> {
    let mut offset = 0usize;
    let mut first_nil = false;
    let mut saw_item = false;
    let mut text_bytes = 0usize;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, 0, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), 0)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            POPUP_DEPRECATED_ITEM_FIELD => return Err(DecodeError::invalid()),
            POPUP_ITEM_FIELD => {
                let payload = field.payload.ok_or_else(DecodeError::invalid)?;
                let (value, is_nil, value_text_bytes) = parse_cell_value(payload, budget, 1)?;
                if !saw_item {
                    if !is_nil {
                        return Err(DecodeError::invalid());
                    }
                    first_nil = true;
                    saw_item = true;
                } else if is_nil {
                    return Err(DecodeError::invalid());
                } else {
                    text_bytes = text_bytes
                        .checked_add(value_text_bytes)
                        .ok_or_else(DecodeError::invalid)?;
                    budget.item(value_text_bytes)?;
                    if value.is_none() {
                        return Err(DecodeError::invalid());
                    }
                    if let Some(visitor) = visitor.as_deref_mut() {
                        visitor.visit_item(PopUpMenuItem {
                            value: value.ok_or_else(DecodeError::invalid)?,
                        })?;
                    }
                }
            },
            _ => budget.mark_unknown(),
        }
    }
    if !saw_item || !first_nil || budget.items == 0 {
        return Err(DecodeError::invalid());
    }
    Ok(PopUpMenuModelSnapshot {
        source,
        first_nil,
        item_count: budget.items,
        text_bytes,
    })
}

fn parse_cell_value<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(Option<&'source str>, bool, usize), DecodeError> {
    let mut offset = 0usize;
    let mut value_type = None;
    let mut string_payload = None;
    let mut wrapper_seen = [false; 5];
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, depth, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), depth)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            CELL_VALUE_TYPE_FIELD => {
                if field.wire != 0 || value_type.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.known_varint()?;
                if !matches!(value, 1..=5) {
                    return Err(DecodeError::invalid());
                }
                value_type = Some(value);
            },
            2..=6 => {
                if field.wire != 2 {
                    return Err(DecodeError::invalid());
                }
                let slot = usize::try_from(field.number - 2).map_err(|_| DecodeError::invalid())?;
                if wrapper_seen[slot] {
                    return Err(DecodeError::invalid());
                }
                wrapper_seen[slot] = true;
                if field.number == CELL_VALUE_STRING_FIELD {
                    string_payload = field.payload;
                }
            },
            _ => budget.mark_unknown(),
        }
    }
    let value_type = value_type.ok_or_else(DecodeError::invalid)?;
    match value_type {
        NIL_TYPE if wrapper_seen.iter().all(|seen| !seen) => {
            if !budget.unknown_fields {
                buffa_cell_value_parity(source, budget)?;
            }
            Ok((None, true, 0))
        },
        STRING_TYPE
            if wrapper_seen[3]
                && !wrapper_seen[..3].iter().any(|seen| *seen)
                && !wrapper_seen[4] =>
        {
            let payload = string_payload.ok_or_else(DecodeError::invalid)?;
            let (value, text_bytes) = parse_string_value(payload, budget, depth + 1)?;
            if !budget.unknown_fields {
                buffa_cell_value_parity(source, budget)?;
                buffa_string_value_parity(payload, budget)?;
            }
            Ok((Some(value), false, text_bytes))
        },
        _ => Err(DecodeError::invalid()),
    }
}

fn parse_string_value<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(&'source str, usize), DecodeError> {
    let mut offset = 0usize;
    let mut value = None;
    let mut format = None;
    let mut explicit = None;
    let mut regex = None;
    let mut case_sensitive = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, depth, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), depth)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            STRING_VALUE_FIELD => {
                if field.wire != 2 || value.is_some() {
                    return Err(DecodeError::invalid());
                }
                let bytes = field.payload.ok_or_else(DecodeError::invalid)?;
                let text = str::from_utf8(bytes).map_err(|_| DecodeError::invalid())?;
                if text.chars().any(char::is_control) {
                    return Err(DecodeError::invalid());
                }
                value = Some((text, bytes.len()));
            },
            STRING_FORMAT_FIELD => {
                if field.wire != 2 || format.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.payload.ok_or_else(DecodeError::invalid)?;
                parse_text_format(payload, budget, depth + 1)?;
                format = Some(());
            },
            STRING_IMPLICIT_FIELD => return Err(DecodeError::invalid()),
            STRING_EXPLICIT_FIELD => set_bool(&mut explicit, field, false)?,
            STRING_REGEX_FIELD => set_bool(&mut regex, field, false)?,
            STRING_CASE_SENSITIVE_REGEX_FIELD => set_bool(&mut case_sensitive, field, false)?,
            _ => budget.mark_unknown(),
        }
    }
    let (text, text_bytes) = value.ok_or_else(DecodeError::invalid)?;
    if format.is_none()
        || explicit != Some(false)
        || regex != Some(false)
        || case_sensitive != Some(false)
    {
        return Err(DecodeError::invalid());
    }
    Ok((text, text_bytes))
}

fn parse_text_format(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), DecodeError> {
    let mut offset = 0usize;
    let mut format_type = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, depth, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), depth)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            FORMAT_TYPE_FIELD => {
                if field.wire != 0 || format_type.is_some() {
                    return Err(DecodeError::invalid());
                }
                format_type = Some(field.known_varint()?);
            },
            _ => budget.mark_unknown(),
        }
    }
    if format_type != Some(FORMAT_TYPE_TEXT) {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn parse_cell_spec<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<CellSpecSnapshot<'source>, DecodeError> {
    let mut offset = 0usize;
    let mut interaction = None;
    let mut model = None;
    let mut starts = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, 0, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), 0)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            CELL_SPEC_INTERACTION_FIELD => {
                if field.wire != 0 || interaction.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.known_varint()?;
                interaction = Some(u32::try_from(value).map_err(|_| DecodeError::invalid())?);
            },
            CELL_SPEC_FORMULA_FIELD | 3..=5 | CELL_SPEC_DEPRECATED_LABEL_FIELD => {
                return Err(DecodeError::invalid());
            },
            CELL_SPEC_MODEL_FIELD => {
                if field.wire != 2 || model.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.payload.ok_or_else(DecodeError::invalid)?;
                model = Some(parse_reference(payload, budget, 1)?);
            },
            CELL_SPEC_FIRST_FIELD => set_bool(&mut starts, field, true)?,
            _ => budget.mark_unknown(),
        }
    }
    if interaction != Some(POPUP_INTERACTION_TYPE) {
        return Err(DecodeError::invalid());
    }
    Ok(CellSpecSnapshot {
        source,
        interaction_type: interaction.ok_or_else(DecodeError::invalid)?,
        popup_model: model.ok_or_else(DecodeError::invalid)?,
        starts_with_first: starts.ok_or_else(DecodeError::invalid)?,
    })
}

pub(super) fn parse_control_cell_spec<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<ControlCellSpecSnapshot<'source>, DecodeError> {
    let mut offset = 0usize;
    let mut interaction = None;
    let mut minimum = None;
    let mut maximum = None;
    let mut increment = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, 0, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), 0)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            CELL_SPEC_INTERACTION_FIELD => {
                if field.wire != 0 || interaction.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.known_varint()?;
                if !matches!(value, 4 | 5 | 6 | 8) {
                    return Err(DecodeError::invalid());
                }
                interaction = Some(u32::try_from(value).map_err(|_| DecodeError::invalid())?);
            },
            3..=5 => {
                if field.wire != 1 {
                    return Err(DecodeError::invalid());
                }
                let value = field.fixed64()?.to_le_bytes();
                let value = f64::from_le_bytes(value);
                if !value.is_finite() {
                    return Err(DecodeError::invalid());
                }
                let target = match field.number {
                    3 => &mut minimum,
                    4 => &mut maximum,
                    5 => &mut increment,
                    _ => unreachable!("matched control range field"),
                };
                if target.is_some() {
                    return Err(DecodeError::invalid());
                }
                *target = Some(value);
            },
            // Formula, popup model, selection, and deprecated label fields
            // are all outside the four strict control projections.
            CELL_SPEC_FORMULA_FIELD
            | CELL_SPEC_MODEL_FIELD
            | CELL_SPEC_FIRST_FIELD
            | CELL_SPEC_DEPRECATED_LABEL_FIELD => return Err(DecodeError::invalid()),
            _ => budget.mark_unknown(),
        }
    }
    let interaction = interaction.ok_or_else(DecodeError::invalid)?;
    let is_range = matches!(
        interaction,
        SLIDER_INTERACTION_TYPE | STEPPER_INTERACTION_TYPE | STAR_RATING_INTERACTION_TYPE
    );
    if is_range {
        let min = minimum.ok_or_else(DecodeError::invalid)?;
        let max = maximum.ok_or_else(DecodeError::invalid)?;
        let inc = increment.ok_or_else(DecodeError::invalid)?;
        if min >= max || inc <= 0.0 || !((max - min) / inc).is_finite() {
            return Err(DecodeError::invalid());
        }
        if interaction == STAR_RATING_INTERACTION_TYPE && (min != 0.0 || max != 5.0 || inc != 1.0) {
            return Err(DecodeError::invalid());
        }
    } else if minimum.is_some() || maximum.is_some() || increment.is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(ControlCellSpecSnapshot {
        source,
        interaction_type: interaction,
        range_control_min: minimum,
        range_control_max: maximum,
        range_control_inc: increment,
    })
}

pub(super) fn parse_control_format<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<ControlFormatSnapshot<'source>, DecodeError> {
    let mut offset = 0usize;
    let mut format_type = None;
    let mut decimal_places = None;
    let mut currency_code = None;
    let mut negative_style = None;
    let mut show_thousands_separator = None;
    let mut use_accounting_style = None;
    let mut duration_style = None;
    let mut base = None;
    let mut base_places = None;
    let mut base_use_minus_sign = None;
    let mut fraction_accuracy = None;
    let mut suppress_date_format = None;
    let mut suppress_time_format = None;
    let mut date_time_format = None;
    let mut duration_unit_largest = None;
    let mut duration_unit_smallest = None;
    let mut control_minimum = None;
    let mut control_maximum = None;
    let mut control_increment = None;
    let mut control_format_type = None;
    let mut slider_orientation = None;
    let mut slider_position = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, 0, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), 0)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            1 => {
                if field.wire != 0 || format_type.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.known_varint()?;
                let value = u32::try_from(value).map_err(|_| DecodeError::invalid())?;
                if !matches!(value, 256..=263 | 267..=269) {
                    return Err(DecodeError::invalid());
                }
                format_type = Some(value);
            },
            2 | 4 | 7 | 8 | 9 | 11 | 15 | 16 => {
                if field.wire != 0 || !field.varint_canonical {
                    return Err(DecodeError::invalid());
                }
                let value =
                    u32::try_from(field.known_varint()?).map_err(|_| DecodeError::invalid())?;
                let target = match field.number {
                    FORMAT_DECIMAL_PLACES_FIELD => &mut decimal_places,
                    FORMAT_NEGATIVE_STYLE_FIELD => &mut negative_style,
                    FORMAT_DURATION_STYLE_FIELD => &mut duration_style,
                    FORMAT_BASE_FIELD => &mut base,
                    FORMAT_BASE_PLACES_FIELD => &mut base_places,
                    FORMAT_FRACTION_ACCURACY_FIELD => &mut fraction_accuracy,
                    FORMAT_DURATION_UNIT_LARGEST_FIELD => &mut duration_unit_largest,
                    FORMAT_DURATION_UNIT_SMALLEST_FIELD => &mut duration_unit_smallest,
                    _ => unreachable!("matched display-format integer field"),
                };
                if target.is_some() {
                    return Err(DecodeError::invalid());
                }
                *target = Some(value);
            },
            3 | 14 => {
                if field.wire != 2 {
                    return Err(DecodeError::invalid());
                }
                let bytes = field.payload.ok_or_else(DecodeError::invalid)?;
                let text = str::from_utf8(bytes).map_err(|_| DecodeError::invalid())?;
                if text.chars().any(char::is_control) {
                    return Err(DecodeError::invalid());
                }
                budget.text(bytes.len())?;
                let target = match field.number {
                    FORMAT_CURRENCY_CODE_FIELD => &mut currency_code,
                    FORMAT_DATE_TIME_FORMAT_FIELD => &mut date_time_format,
                    _ => unreachable!("matched display-format string field"),
                };
                if target.is_some() {
                    return Err(DecodeError::invalid());
                }
                *target = Some(text);
            },
            5 | 6 | 10 | 12 | 13 => {
                let target = match field.number {
                    FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => &mut show_thousands_separator,
                    FORMAT_USE_ACCOUNTING_STYLE_FIELD => &mut use_accounting_style,
                    FORMAT_BASE_USE_MINUS_SIGN_FIELD => &mut base_use_minus_sign,
                    FORMAT_SUPPRESS_DATE_FORMAT_FIELD => &mut suppress_date_format,
                    FORMAT_SUPPRESS_TIME_FORMAT_FIELD => &mut suppress_time_format,
                    _ => unreachable!("matched display-format bool field"),
                };
                set_bool(target, field, false)?;
            },
            FORMAT_CONTROL_MINIMUM_FIELD..=FORMAT_CONTROL_INCREMENT_FIELD => {
                if field.wire != 1 {
                    return Err(DecodeError::invalid());
                }
                let value = f64::from_le_bytes(field.fixed64()?.to_le_bytes());
                if !value.is_finite() {
                    return Err(DecodeError::invalid());
                }
                let target = match field.number {
                    FORMAT_CONTROL_MINIMUM_FIELD => &mut control_minimum,
                    FORMAT_CONTROL_MAXIMUM_FIELD => &mut control_maximum,
                    FORMAT_CONTROL_INCREMENT_FIELD => &mut control_increment,
                    _ => unreachable!("matched control format field"),
                };
                if target.is_some() {
                    return Err(DecodeError::invalid());
                }
                *target = Some(value);
            },
            FORMAT_CONTROL_FORMAT_TYPE_FIELD..=FORMAT_SLIDER_POSITION_FIELD => {
                if field.wire != 0 || !field.varint_canonical {
                    return Err(DecodeError::invalid());
                }
                let target = match field.number {
                    FORMAT_CONTROL_FORMAT_TYPE_FIELD => &mut control_format_type,
                    FORMAT_SLIDER_ORIENTATION_FIELD => &mut slider_orientation,
                    FORMAT_SLIDER_POSITION_FIELD => &mut slider_position,
                    _ => unreachable!("matched control format field"),
                };
                if target.is_some() {
                    return Err(DecodeError::invalid());
                }
                *target =
                    Some(u32::try_from(field.known_varint()?).map_err(|_| DecodeError::invalid())?);
            },
            _ => budget.mark_unknown(),
        }
    }
    let format_type = format_type.ok_or_else(DecodeError::invalid)?;
    if matches!(format_type, 263 | 267)
        && (decimal_places.is_some()
            || currency_code.is_some()
            || negative_style.is_some()
            || show_thousands_separator.is_some()
            || use_accounting_style.is_some()
            || duration_style.is_some()
            || base.is_some()
            || base_places.is_some()
            || base_use_minus_sign.is_some()
            || fraction_accuracy.is_some()
            || suppress_date_format.is_some()
            || suppress_time_format.is_some()
            || date_time_format.is_some()
            || duration_unit_largest.is_some()
            || duration_unit_smallest.is_some()
            || control_minimum.is_some()
            || control_maximum.is_some()
            || control_increment.is_some()
            || control_format_type.is_some()
            || slider_orientation.is_some()
            || slider_position.is_some())
    {
        return Err(DecodeError::invalid());
    }
    if control_minimum.is_some() != control_maximum.is_some()
        || control_minimum.is_some() != control_increment.is_some()
    {
        return Err(DecodeError::invalid());
    }
    if let (Some(min), Some(max), Some(inc)) = (control_minimum, control_maximum, control_increment)
        && (min >= max || inc <= 0.0 || !((max - min) / inc).is_finite())
    {
        return Err(DecodeError::invalid());
    }
    Ok(ControlFormatSnapshot {
        source,
        format_type,
        decimal_places,
        currency_code,
        negative_style,
        show_thousands_separator,
        use_accounting_style,
        duration_style,
        base,
        base_places,
        base_use_minus_sign,
        fraction_accuracy,
        suppress_date_format,
        suppress_time_format,
        date_time_format,
        duration_unit_largest,
        duration_unit_smallest,
        control_minimum,
        control_maximum,
        control_increment,
        control_format_type,
        slider_orientation,
        slider_position,
    })
}

fn parse_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.reference(source.len())?;
    let mut offset = 0usize;
    let mut identifier = None;
    while offset < source.len() {
        let field = parse_one_field_limited(source, offset, depth, budget.options.recursion_limit)?;
        budget.field(field.raw.len(), depth)?;
        budget.nested_fields(
            field.nested_fields,
            field.nested_work_bytes,
            field.nested_max_depth,
        )?;
        offset = field.end;
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if field.wire != 0 || identifier.is_some() {
                    return Err(DecodeError::invalid());
                }
                identifier = Some(field.known_varint()?);
            },
            // These legacy fields are omitted by the canonical writer.  A
            // source-preserving CellSpec rewrite has no safe way to retain
            // their exact presence/framing, so reject them even when their
            // values are the benign defaults (zero/false).
            REFERENCE_TYPE_FIELD | REFERENCE_EXTERNAL_FIELD => {
                return Err(DecodeError::invalid());
            },
            _ => budget.mark_unknown(),
        }
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(DecodeError::invalid)?;
    Ok(ReferenceSnapshot {
        identifier,
        deprecated_type: None,
        deprecated_is_external: None,
    })
}

pub(super) fn set_bool(
    target: &mut Option<bool>,
    field: Field<'_>,
    expected_presence: bool,
) -> Result<(), DecodeError> {
    if field.wire != 0 || target.is_some() {
        return Err(DecodeError::invalid());
    }
    let value = field.known_varint()?;
    if value > 1 {
        return Err(DecodeError::invalid());
    }
    if expected_presence && value > 1 {
        return Err(DecodeError::invalid());
    }
    *target = Some(value != 0);
    Ok(())
}

pub(super) fn parse_cell_value_for_iterator(source: &[u8]) -> Result<Option<&str>, DecodeError> {
    let mut budget = Budget::new(source, DecodeOptions::for_source(source))?;
    let (value, is_nil, _) = parse_cell_value(source, &mut budget, 1)?;
    if is_nil {
        return Ok(None);
    }
    value.map(Some).ok_or_else(DecodeError::invalid)
}
