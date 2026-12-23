use super::{
    DecodeError, FieldSpan, MeasureContext, NonZeroU64, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, ReferenceSnapshot,
    UUID_LOWER_FIELD, UUID_UPPER_FIELD, UuidSnapshot, add_len, decode_int32_checked,
    emit_length_delimited_header, emit_optional_bool, emit_varint_field, field_bytes, field_varint,
    field_wire, for_each_field_for_emit, parse_field_for_emit, require_bool, varint_field_len,
};

fn parse_uuid_for_emit(source: &[u8]) -> Result<UuidSnapshot, DecodeError> {
    let mut offset = 0;
    let mut lower = None;
    let mut upper = None;
    while offset < source.len() {
        let field = parse_field_for_emit(source, &mut offset)?;
        match field.number {
            UUID_LOWER_FIELD => {
                field_wire(field, 0)?;
                if lower.replace(field_varint(source, field)?).is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
            },
            UUID_UPPER_FIELD => {
                field_wire(field, 0)?;
                if upper.replace(field_varint(source, field)?).is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
            },
            _ => {},
        }
    }
    Ok(UuidSnapshot::new(
        lower.ok_or_else(|| DecodeError::missing("TSP.UUID.lower"))?,
        upper.ok_or_else(|| DecodeError::missing("TSP.UUID.upper"))?,
    ))
}

fn parse_reference_for_emit(source: &[u8]) -> Result<ReferenceSnapshot, DecodeError> {
    let mut offset = 0;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while offset < source.len() {
        let field = parse_field_for_emit(source, &mut offset)?;
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                field_wire(field, 0)?;
                if identifier.replace(field_varint(source, field)?).is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                field_wire(field, 0)?;
                if deprecated_type
                    .replace(decode_int32_checked(field_varint(source, field)?)?)
                    .is_some()
                {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                field_wire(field, 0)?;
                if deprecated_is_external
                    .replace(require_bool(field_varint(source, field)?)?)
                    .is_some()
                {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
            },
            _ => {},
        }
    }
    let identifier = NonZeroU64::new(
        identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?,
    )
    .ok_or_else(|| DecodeError::invalid("reference identifier is zero"))?;
    Ok(ReferenceSnapshot {
        identifier,
        deprecated_type,
        deprecated_is_external,
    })
}

pub(super) fn source_uuid_matches(
    source: &[u8],
    field: FieldSpan,
    expected: UuidSnapshot,
) -> Result<bool, DecodeError> {
    Ok(parse_uuid_for_emit(field_bytes(source, field)?)? == expected)
}

pub(super) fn source_reference_matches(
    source: &[u8],
    field: FieldSpan,
    expected: ReferenceSnapshot,
) -> Result<bool, DecodeError> {
    Ok(parse_reference_for_emit(field_bytes(source, field)?)? == expected)
}

pub(super) fn source_varint_matches(
    source: &[u8],
    field: FieldSpan,
    expected: u64,
) -> Result<bool, DecodeError> {
    Ok(field_varint(source, field)? == expected)
}

fn measure_uuid_payload_rewrite(
    source: &[u8],
    desired: UuidSnapshot,
) -> Result<usize, DecodeError> {
    measure_uuid_payload_rewrite_inner(source, desired, None, 0)
}

pub(super) fn measure_uuid_payload_rewrite_with_context(
    source: &[u8],
    desired: UuidSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<usize, DecodeError> {
    measure_uuid_payload_rewrite_inner(source, desired, Some(context), depth)
}

fn measure_uuid_payload_rewrite_inner(
    source: &[u8],
    desired: UuidSnapshot,
    mut context: Option<&mut MeasureContext<'_>>,
    depth: u32,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut lower_seen = false;
    let mut upper_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            UUID_LOWER_FIELD => {
                if lower_seen {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
                lower_seen = true;
                if source_varint_matches(source, field, desired.lower)? {
                    add_len(&mut total, field.end - field.start)?;
                } else {
                    add_len(
                        &mut total,
                        varint_field_len(UUID_LOWER_FIELD, desired.lower),
                    )?;
                }
            },
            UUID_UPPER_FIELD => {
                if upper_seen {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
                upper_seen = true;
                if source_varint_matches(source, field, desired.upper)? {
                    add_len(&mut total, field.end - field.start)?;
                } else {
                    add_len(
                        &mut total,
                        varint_field_len(UUID_UPPER_FIELD, desired.upper),
                    )?;
                }
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !lower_seen {
        return Err(DecodeError::missing("TSP.UUID.lower"));
    }
    if !upper_seen {
        return Err(DecodeError::missing("TSP.UUID.upper"));
    }
    if let Some(context) = context.take() {
        context.source_message(source, total, 0, 0, depth)?;
    }
    Ok(total)
}

fn emit_uuid_payload_preserving(
    source: &[u8],
    desired: UuidSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let size = measure_uuid_payload_rewrite(source, desired)?;
    let start = output.len();
    let mut lower_seen = false;
    let mut upper_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            UUID_LOWER_FIELD => {
                lower_seen = true;
                if source_varint_matches(source, field, desired.lower)? {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_varint_field(UUID_LOWER_FIELD, desired.lower, output);
                }
            },
            UUID_UPPER_FIELD => {
                upper_seen = true;
                if source_varint_matches(source, field, desired.upper)? {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_varint_field(UUID_UPPER_FIELD, desired.upper, output);
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
        Ok(())
    })?;
    let written = output
        .len()
        .checked_sub(start)
        .ok_or_else(DecodeError::projection)?;
    if !lower_seen || !upper_seen || written != size {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn measure_reference_payload_rewrite(
    source: &[u8],
    desired: ReferenceSnapshot,
) -> Result<usize, DecodeError> {
    measure_reference_payload_rewrite_inner(source, desired, None, 0)
}

pub(super) fn measure_reference_payload_rewrite_with_context(
    source: &[u8],
    desired: ReferenceSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<usize, DecodeError> {
    measure_reference_payload_rewrite_inner(source, desired, Some(context), depth)
}

fn measure_reference_payload_rewrite_inner(
    source: &[u8],
    desired: ReferenceSnapshot,
    mut context: Option<&mut MeasureContext<'_>>,
    depth: u32,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut identifier_seen = false;
    let mut deprecated_type_seen = false;
    let mut external_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier_seen {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
                identifier_seen = true;
                if source_varint_matches(source, field, desired.identifier.get())? {
                    add_len(&mut total, field.end - field.start)?;
                } else {
                    add_len(
                        &mut total,
                        varint_field_len(REFERENCE_IDENTIFIER_FIELD, desired.identifier.get()),
                    )?;
                }
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type_seen {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
                deprecated_type_seen = true;
                if let Some(value) = desired.deprecated_type {
                    let encoded = value as i64 as u64;
                    if source_varint_matches(source, field, encoded)? {
                        add_len(&mut total, field.end - field.start)?;
                    } else {
                        add_len(
                            &mut total,
                            varint_field_len(REFERENCE_DEPRECATED_TYPE_FIELD, encoded),
                        )?;
                    }
                }
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if external_seen {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                external_seen = true;
                if let Some(value) = desired.deprecated_is_external {
                    if source_varint_matches(source, field, u64::from(value))? {
                        add_len(&mut total, field.end - field.start)?;
                    } else {
                        add_len(
                            &mut total,
                            varint_field_len(REFERENCE_DEPRECATED_EXTERNAL_FIELD, u64::from(value)),
                        )?;
                    }
                }
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !identifier_seen {
        return Err(DecodeError::missing("TSP.Reference.identifier"));
    }
    if !deprecated_type_seen {
        if let Some(value) = desired.deprecated_type {
            add_len(
                &mut total,
                varint_field_len(REFERENCE_DEPRECATED_TYPE_FIELD, value as i64 as u64),
            )?;
        }
    }
    if !external_seen {
        if let Some(value) = desired.deprecated_is_external {
            add_len(
                &mut total,
                varint_field_len(REFERENCE_DEPRECATED_EXTERNAL_FIELD, u64::from(value)),
            )?;
        }
    }
    if let Some(context) = context.take() {
        let omitted_fields = usize::from(deprecated_type_seen && desired.deprecated_type.is_none())
            + usize::from(external_seen && desired.deprecated_is_external.is_none());
        let appended_fields =
            usize::from(!deprecated_type_seen && desired.deprecated_type.is_some())
                + usize::from(!external_seen && desired.deprecated_is_external.is_some());
        context.source_message(source, total, omitted_fields, appended_fields, depth)?;
    }
    Ok(total)
}

fn emit_reference_payload_preserving(
    source: &[u8],
    desired: ReferenceSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let size = measure_reference_payload_rewrite(source, desired)?;
    let start = output.len();
    let mut identifier_seen = false;
    let mut deprecated_type_seen = false;
    let mut external_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                identifier_seen = true;
                if source_varint_matches(source, field, desired.identifier.get())? {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_varint_field(REFERENCE_IDENTIFIER_FIELD, desired.identifier.get(), output);
                }
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                deprecated_type_seen = true;
                if let Some(value) = desired.deprecated_type {
                    let encoded = value as i64 as u64;
                    if source_varint_matches(source, field, encoded)? {
                        output.extend_from_slice(&source[field.start..field.end]);
                    } else {
                        emit_varint_field(REFERENCE_DEPRECATED_TYPE_FIELD, encoded, output);
                    }
                }
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                external_seen = true;
                if let Some(value) = desired.deprecated_is_external {
                    if source_varint_matches(source, field, u64::from(value))? {
                        output.extend_from_slice(&source[field.start..field.end]);
                    } else {
                        emit_varint_field(
                            REFERENCE_DEPRECATED_EXTERNAL_FIELD,
                            u64::from(value),
                            output,
                        );
                    }
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
        Ok(())
    })?;
    if !identifier_seen {
        return Err(DecodeError::missing("TSP.Reference.identifier"));
    }
    if !deprecated_type_seen {
        if let Some(value) = desired.deprecated_type {
            emit_varint_field(REFERENCE_DEPRECATED_TYPE_FIELD, value as i64 as u64, output);
        }
    }
    if !external_seen {
        if let Some(value) = desired.deprecated_is_external {
            emit_varint_field(
                REFERENCE_DEPRECATED_EXTERNAL_FIELD,
                u64::from(value),
                output,
            );
        }
    }
    let written = output
        .len()
        .checked_sub(start)
        .ok_or_else(DecodeError::projection)?;
    if written != size {
        return Err(DecodeError::projection());
    }
    Ok(())
}

pub(super) fn emit_u32_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: u32,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if source_varint_matches(source, field, u64::from(value))? {
        output.extend_from_slice(&source[field.start..field.end]);
    } else {
        emit_varint_field(number, u64::from(value), output);
    }
    Ok(())
}

pub(super) fn emit_optional_u32_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<u32>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        emit_u32_field_preserving(source, field, number, value, output)?;
    }
    Ok(())
}

pub(super) fn emit_optional_bool_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<bool>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        if source_varint_matches(source, field, u64::from(value))? {
            output.extend_from_slice(&source[field.start..field.end]);
        } else {
            emit_optional_bool(number, Some(value), output);
        }
    }
    Ok(())
}

pub(super) fn emit_optional_reference_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<ReferenceSnapshot>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        if source_reference_matches(source, field, value)? {
            output.extend_from_slice(&source[field.start..field.end]);
        } else {
            emit_reference_field_preserving(source, field, number, value, output)?;
        }
    }
    Ok(())
}

pub(super) fn emit_uuid_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    desired: UuidSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if source_uuid_matches(source, field, desired)? {
        output.extend_from_slice(&source[field.start..field.end]);
    } else {
        let payload = field_bytes(source, field)?;
        let payload_len = measure_uuid_payload_rewrite(payload, desired)?;
        emit_length_delimited_header(number, payload_len, output);
        emit_uuid_payload_preserving(payload, desired, output)?;
    }
    Ok(())
}

pub(super) fn emit_reference_field_preserving(
    source: &[u8],
    field: FieldSpan,
    number: u32,
    desired: ReferenceSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if source_reference_matches(source, field, desired)? {
        output.extend_from_slice(&source[field.start..field.end]);
    } else {
        let payload = field_bytes(source, field)?;
        let payload_len = measure_reference_payload_rewrite(payload, desired)?;
        emit_length_delimited_header(number, payload_len, output);
        emit_reference_payload_preserving(payload, desired, output)?;
    }
    Ok(())
}
