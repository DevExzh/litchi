use super::{Budget, DecodeError, DecodeLimit, DecodeOptions, MAX_RECURSION, size_of, str};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct FieldSpan {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) value_canonical: bool,
    pub(super) length_canonical: bool,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Varint {
    pub(super) value: u64,
    pub(super) canonical: bool,
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: source.len(),
            maximum: options.max_input_bytes,
        }));
    }
    if source.len() > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: source.len(),
            maximum: options.max_output_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

pub(super) fn scan_fields(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<FieldSpan>, DecodeError> {
    budget.depth(depth)?;
    budget.work(source.len())?;
    let mut fields = Vec::new();
    let lower = source.len() / 2;
    let reserve = lower.min(options.max_fields).min(32);
    if reserve != 0 {
        let bytes = reserve
            .checked_mul(size_of::<FieldSpan>())
            .ok_or_else(DecodeError::projection)?;
        budget.allocation(bytes)?;
        fields
            .try_reserve_exact(reserve)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    let mut offset = 0;
    while offset < source.len() {
        let field = parse_field(source, &mut offset, budget, depth)?;
        if fields.len() == fields.capacity() {
            let additional = fields.capacity().max(1).min(
                options
                    .max_fields
                    .checked_sub(fields.len())
                    .unwrap_or(0)
                    .max(1),
            );
            let bytes = additional
                .checked_mul(size_of::<FieldSpan>())
                .ok_or_else(DecodeError::projection)?;
            budget.allocation(bytes)?;
            fields
                .try_reserve_exact(additional)
                .map_err(|_| DecodeError::allocation(bytes))?;
        }
        fields.push(field);
    }
    Ok(fields)
}

fn parse_field(
    source: &[u8],
    offset: &mut usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<FieldSpan, DecodeError> {
    let start = *offset;
    let key = read_varint(source, offset)?;
    if !key.canonical {
        return Err(DecodeError::noncanonical("protobuf field key"));
    }
    let raw = u32::try_from(key.value).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
    let number = raw >> 3;
    let wire = u8::try_from(raw & 7).map_err(|_| buffa::DecodeError::InvalidWireType(raw & 7))?;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER || wire == 4 {
        return Err(buffa::DecodeError::InvalidFieldNumber.into());
    }
    budget.field()?;
    // For length-delimited fields, the selected value starts after the
    // length varint. Scalar/fixed/group values start immediately after the
    // key, so this default remains correct for those wire forms.
    let mut value_start = *offset;
    let (value_end, value_canonical, length_canonical) = match wire {
        0 => {
            let value = read_varint(source, offset)?;
            (*offset, value.canonical, true)
        },
        1 => {
            let end = offset.checked_add(8).ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, true)
        },
        2 => {
            let length = read_varint(source, offset)?;
            let length_value =
                usize::try_from(length.value).map_err(|_| buffa::DecodeError::MessageTooLarge)?;
            let payload_start = *offset;
            value_start = payload_start;
            let end = payload_start
                .checked_add(length_value)
                .ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, length.canonical)
        },
        3 => {
            let end = skip_group(source, offset, budget, depth, number)?;
            (end, true, true)
        },
        5 => {
            let end = offset.checked_add(4).ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, true)
        },
        _ => return Err(buffa::DecodeError::InvalidWireType(raw & 7).into()),
    };
    Ok(FieldSpan {
        number,
        wire,
        start,
        end: *offset,
        value_start,
        value_end,
        value_canonical,
        length_canonical,
    })
}

pub(super) fn child_depth(depth: u32) -> Result<u32, DecodeError> {
    depth.checked_add(1).ok_or_else(DecodeError::projection)
}

fn skip_group(
    source: &[u8],
    offset: &mut usize,
    budget: &mut Budget,
    depth: u32,
    opening_number: u32,
) -> Result<usize, DecodeError> {
    budget.depth(child_depth(depth)?)?;
    loop {
        if *offset >= source.len() {
            return Err(buffa::DecodeError::UnexpectedEof.into());
        }
        let key = read_varint(source, offset)?;
        if !key.canonical {
            return Err(DecodeError::noncanonical("protobuf group field key"));
        }
        let raw = u32::try_from(key.value).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
        let number = raw >> 3;
        let wire = raw & 7;
        if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
            return Err(buffa::DecodeError::InvalidFieldNumber.into());
        }
        budget.field()?;
        match wire {
            4 if number == opening_number => return Ok(*offset),
            4 => return Err(buffa::DecodeError::InvalidEndGroup(number).into()),
            3 => {
                // `depth` identifies the containing message/group.  Pass the
                // next level into the recursive call so its own
                // `child_depth` check observes one additional nesting level
                // for every nested group.  Reusing `depth` here would let an
                // arbitrarily deep unknown-group chain bypass the strict
                // recursion ceiling.
                skip_group(source, offset, budget, child_depth(depth)?, number)?;
            },
            0 => {
                let _ = read_varint(source, offset)?;
            },
            1 => {
                let end = offset.checked_add(8).ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            2 => {
                let length = read_varint(source, offset)?;
                if !length.canonical {
                    return Err(DecodeError::noncanonical("protobuf group length"));
                }
                let length = usize::try_from(length.value)
                    .map_err(|_| buffa::DecodeError::MessageTooLarge)?;
                let end = offset
                    .checked_add(length)
                    .ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            5 => {
                let end = offset.checked_add(4).ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            _ => return Err(buffa::DecodeError::InvalidWireType(wire).into()),
        }
    }
}

pub(super) fn read_varint(source: &[u8], offset: &mut usize) -> Result<Varint, DecodeError> {
    let start = *offset;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *source
            .get(*offset)
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        *offset = offset.checked_add(1).ok_or_else(DecodeError::projection)?;
        if index == 9 && byte > 1 {
            return Err(buffa::DecodeError::VarintTooLong.into());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = *offset - start;
            return Ok(Varint {
                value,
                canonical: consumed == varint_len(value),
            });
        }
    }
    Err(buffa::DecodeError::VarintTooLong.into())
}

pub(super) const fn varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 128 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn field_wire(field: FieldSpan, expected: u8) -> Result<(), DecodeError> {
    if field.wire != expected {
        return Err(buffa::DecodeError::WireTypeMismatch {
            field_number: field.number,
            expected,
            actual: field.wire,
        }
        .into());
    }
    if expected == 2 && !field.length_canonical {
        return Err(DecodeError::noncanonical("length-delimited size"));
    }
    if expected == 0 && !field.value_canonical {
        return Err(DecodeError::noncanonical("protobuf varint value"));
    }
    Ok(())
}

pub(super) fn field_varint(source: &[u8], field: FieldSpan) -> Result<u64, DecodeError> {
    field_wire(field, 0)?;
    let mut offset = field.value_start;
    Ok(read_varint(source, &mut offset)?.value)
}

pub(super) fn field_bytes(source: &[u8], field: FieldSpan) -> Result<&[u8], DecodeError> {
    field_wire(field, 2)?;
    Ok(&source[field.value_start..field.value_end])
}

pub(super) fn field_f64(source: &[u8], field: FieldSpan) -> Result<(), DecodeError> {
    field_wire(field, 1)?;
    let _ = &source[field.value_start..field.value_end];
    Ok(())
}

pub(super) fn field_string(source: &[u8], field: FieldSpan) -> Result<(), DecodeError> {
    let bytes = field_bytes(source, field)?;
    str::from_utf8(bytes).map_err(|_| buffa::DecodeError::InvalidUtf8)?;
    Ok(())
}

pub(super) fn singular(
    source: &[u8],
    fields: &[FieldSpan],
    number: u32,
    expected_wire: u8,
    name: &'static str,
) -> Result<Option<FieldSpan>, DecodeError> {
    let mut found = None;
    for &field in fields.iter().filter(|field| field.number == number) {
        field_wire(field, expected_wire)?;
        if found.replace(field).is_some() {
            return Err(DecodeError::duplicate(name));
        }
    }
    let _ = source;
    Ok(found)
}

pub(super) fn require_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}

pub(super) fn optional_bool(
    source: &[u8],
    fields: &[FieldSpan],
    number: u32,
    name: &'static str,
) -> Result<Option<bool>, DecodeError> {
    singular(source, fields, number, 0, name)?
        .map(|field| require_bool(field_varint(source, field)?))
        .transpose()
}

pub(super) fn decode_int32_checked(value: u64) -> Result<i32, DecodeError> {
    // Protobuf int32 values are sign-extended to the ten-byte uint64 form.
    // Positive values use the short canonical form; negative values carry
    // ones in the high 32 bits and start at -2^31.
    if value <= i32::MAX as u64 || value >= 0xffff_ffff_8000_0000 {
        Ok(value as i32)
    } else {
        Err(DecodeError::noncanonical(
            "int32 scalar is not sign-extended",
        ))
    }
}
