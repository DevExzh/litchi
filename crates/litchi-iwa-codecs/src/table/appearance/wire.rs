use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_DEFAULT_RECURSION, MAX_FIELD_NUMBER,
    MODEL_STYLE_REFERENCE_FIELD, encoded_varint_len,
};

pub(super) fn ensure_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: source.len(),
            maximum: options.max_input_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_DEFAULT_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_DEFAULT_RECURSION,
        }));
    }
    Ok(())
}

pub(super) fn parse_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<u64, DecodeError> {
    parse_reference_with_zero_policy(source, depth, budget, false)
}

pub(super) fn parse_model_style_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<u64, DecodeError> {
    parse_reference_with_zero_policy(source, depth, budget, true)
}

fn parse_reference_with_zero_policy(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
    allow_zero: bool,
) -> Result<u64, DecodeError> {
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    scan_fields(source, depth, budget, |field, _budget| {
        match field.number {
            MODEL_STYLE_REFERENCE_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid("duplicate reference identifier"));
                }
                identifier = Some(canonical_value(field)?);
            },
            2 => {
                if field.wire != 0 {
                    return Err(DecodeError::invalid("reference type wire"));
                }
                if deprecated_type.is_some() {
                    return Err(DecodeError::invalid("duplicate reference type"));
                }
                let value = canonical_value(field)?;
                if value != 0 {
                    return Err(DecodeError::invalid("unsupported reference type"));
                }
                deprecated_type = Some(value);
            },
            3 => {
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::invalid("duplicate reference external flag"));
                }
                if canonical_bool(field)? {
                    return Err(DecodeError::invalid("external appearance reference"));
                }
                deprecated_is_external = Some(false);
            },
            _ => {},
        }
        Ok(())
    })?;
    identifier
        .filter(|value| allow_zero || *value != 0)
        .ok_or_else(|| DecodeError::invalid("reference identifier is missing or zero"))
}

pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) fn new(options: DecodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work: 0,
            max_depth: 0,
        }
    }
    pub(super) fn charge(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid("field count overflow"))?;
        self.work = self
            .work
            .checked_add(bytes)
            .ok_or_else(|| DecodeError::invalid("work count overflow"))?;
        self.max_depth = self.max_depth.max(depth);
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        if self.work > self.options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: self.work,
                maximum: self.options.max_work_bytes,
            }));
        }
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }
    pub(super) fn charge_fields(&mut self, fields: usize, depth: u32) -> Result<(), DecodeError> {
        for _ in 0..fields {
            self.charge(1, depth)?;
        }
        Ok(())
    }
    pub(super) fn report(&self, input: usize, output: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: input,
            output_bytes: output,
            fields: self.fields,
            work_bytes: self.work,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: 0,
            scratch_bytes: 0,
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) raw: &'source [u8],
    pub(super) payload: &'source [u8],
}

impl<'source> Field<'source> {
    pub(super) fn length(self) -> Result<&'source [u8], DecodeError> {
        if self.wire == 2 {
            Ok(self.payload)
        } else {
            Err(DecodeError::invalid("expected length-delimited field"))
        }
    }
    pub(super) fn bytes(self) -> Result<&'source [u8], DecodeError> {
        self.length()
    }
}

pub(super) fn scan_fields<'source, F>(
    source: &'source [u8],
    depth: u32,
    budget: &mut Budget,
    mut visit: F,
) -> Result<(), DecodeError>
where
    F: FnMut(Field<'source>, &mut Budget) -> Result<(), DecodeError>,
{
    if depth > budget.options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: depth,
            maximum: budget.options.recursion_limit,
        }));
    }
    let mut offset = 0usize;
    while offset < source.len() {
        let (field, next) = parse_field(source, offset)?;
        if field.wire == 4 {
            return Err(DecodeError::invalid("unexpected end group"));
        }
        budget.charge(field.raw.len(), depth)?;
        visit(field, budget)?;
        if field.wire == 3 {
            scan_group_fields(field.payload, depth.saturating_add(1), budget)?;
        }
        offset = next;
    }
    Ok(())
}

fn scan_group_fields(source: &[u8], depth: u32, budget: &mut Budget) -> Result<(), DecodeError> {
    let mut offset = 0usize;
    while offset < source.len() {
        let (field, next) = parse_field(source, offset)?;
        budget.charge(field.raw.len(), depth)?;
        if field.wire == 4 {
            return Err(DecodeError::invalid("unexpected end group"));
        }
        if field.wire == 3 {
            scan_group_fields(field.payload, depth.saturating_add(1), budget)?;
        }
        offset = next;
    }
    Ok(())
}

pub(super) fn parse_field(source: &[u8], start: usize) -> Result<(Field<'_>, usize), DecodeError> {
    let (key, key_len) = decode_varint(&source[start..], true)?;
    if key == 0 {
        return Err(DecodeError::invalid("zero protobuf key"));
    }
    let number =
        u32::try_from(key >> 3).map_err(|_| DecodeError::invalid("field number overflow"))?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid("field number out of range"));
    }
    let wire = u8::try_from(key & 7).map_err(|_| DecodeError::invalid("wire type overflow"))?;
    if wire == 6 || wire == 7 {
        return Err(DecodeError::invalid("reserved wire type"));
    }
    let cursor = start
        .checked_add(key_len)
        .ok_or_else(|| DecodeError::invalid("field overflow"))?;
    match wire {
        0 => {
            let (_, value_len) = decode_varint(&source[cursor..], false)?;
            let end = cursor
                .checked_add(value_len)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("truncated varint"));
            }
            Ok((
                Field {
                    number,
                    wire,
                    raw: &source[start..end],
                    payload: &source[cursor..end],
                },
                end,
            ))
        },
        1 => {
            let end = cursor
                .checked_add(8)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("truncated fixed64"));
            }
            Ok((
                Field {
                    number,
                    wire,
                    raw: &source[start..end],
                    payload: &source[cursor..end],
                },
                end,
            ))
        },
        2 => {
            let (length, length_len) = decode_varint(&source[cursor..], true)?;
            let payload_start = cursor
                .checked_add(length_len)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            let payload_end = payload_start
                .checked_add(
                    usize::try_from(length).map_err(|_| DecodeError::invalid("length overflow"))?,
                )
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            if payload_end > source.len() {
                return Err(DecodeError::invalid("truncated length-delimited field"));
            }
            Ok((
                Field {
                    number,
                    wire,
                    raw: &source[start..payload_end],
                    payload: &source[payload_start..payload_end],
                },
                payload_end,
            ))
        },
        3 => {
            let payload_start = cursor;
            let (end, payload_end) = find_group_end(source, payload_start, number)?;
            Ok((
                Field {
                    number,
                    wire,
                    raw: &source[start..end],
                    payload: &source[payload_start..payload_end],
                },
                end,
            ))
        },
        4 => Ok((
            Field {
                number,
                wire,
                raw: &source[start..cursor],
                payload: &source[cursor..cursor],
            },
            cursor,
        )),
        5 => {
            let end = cursor
                .checked_add(4)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("truncated fixed32"));
            }
            Ok((
                Field {
                    number,
                    wire,
                    raw: &source[start..end],
                    payload: &source[cursor..end],
                },
                end,
            ))
        },
        _ => Err(DecodeError::invalid("unsupported wire type")),
    }
}

fn find_group_end(
    source: &[u8],
    mut offset: usize,
    group: u32,
) -> Result<(usize, usize), DecodeError> {
    let mut stack = [0u32; MAX_DEFAULT_RECURSION as usize];
    let mut stack_len = 1usize;
    stack[0] = group;
    while offset < source.len() {
        let field_start = offset;
        let (number, wire, next) = parse_field_shallow(source, offset)?;
        match wire {
            3 => {
                if stack_len == stack.len() {
                    return Err(DecodeError::limit(DecodeLimit::Nesting {
                        observed: stack_len.saturating_add(1) as u32,
                        maximum: MAX_DEFAULT_RECURSION,
                    }));
                }
                stack[stack_len] = number;
                stack_len += 1;
                offset = next;
            },
            4 => {
                if stack_len == 0 || stack[stack_len - 1] != number {
                    return Err(DecodeError::invalid("mismatched end group"));
                }
                stack_len -= 1;
                if stack_len == 0 {
                    return Ok((next, field_start));
                }
                offset = next;
            },
            _ => {
                offset = next;
            },
        }
    }
    Err(DecodeError::invalid("unterminated group"))
}

fn parse_field_shallow(source: &[u8], start: usize) -> Result<(u32, u8, usize), DecodeError> {
    let (key, key_len) = decode_varint(&source[start..], true)?;
    if key == 0 {
        return Err(DecodeError::invalid("zero protobuf key"));
    }
    let number =
        u32::try_from(key >> 3).map_err(|_| DecodeError::invalid("field number overflow"))?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid("field number out of range"));
    }
    let wire = u8::try_from(key & 7).map_err(|_| DecodeError::invalid("wire type overflow"))?;
    if wire == 6 || wire == 7 {
        return Err(DecodeError::invalid("reserved wire type"));
    }
    let cursor = start
        .checked_add(key_len)
        .ok_or_else(|| DecodeError::invalid("field overflow"))?;
    let end = match wire {
        0 => {
            let (_, value_len) = decode_varint(&source[cursor..], false)?;
            cursor
                .checked_add(value_len)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?
        },
        1 => cursor
            .checked_add(8)
            .ok_or_else(|| DecodeError::invalid("field overflow"))?,
        2 => {
            let (length, length_len) = decode_varint(&source[cursor..], true)?;
            let payload_start = cursor
                .checked_add(length_len)
                .ok_or_else(|| DecodeError::invalid("field overflow"))?;
            payload_start
                .checked_add(
                    usize::try_from(length).map_err(|_| DecodeError::invalid("length overflow"))?,
                )
                .ok_or_else(|| DecodeError::invalid("field overflow"))?
        },
        3 | 4 => cursor,
        5 => cursor
            .checked_add(4)
            .ok_or_else(|| DecodeError::invalid("field overflow"))?,
        _ => return Err(DecodeError::invalid("unsupported wire type")),
    };
    if end > source.len() {
        return Err(DecodeError::invalid("truncated field"));
    }
    Ok((number, wire, end))
}

fn decode_varint(source: &[u8], canonical: bool) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    for (index, byte) in source.iter().copied().take(10).enumerate() {
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid("varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let length = index + 1;
            if canonical && encoded_varint_len(value) != length {
                return Err(DecodeError::invalid("non-canonical varint"));
            }
            return Ok((value, length));
        }
    }
    Err(DecodeError::invalid("unterminated varint"))
}

pub(super) fn canonical_value(field: Field<'_>) -> Result<u64, DecodeError> {
    if field.wire != 0 {
        return Err(DecodeError::invalid("expected varint field"));
    }
    let (value, length) = decode_varint(field.payload, true)?;
    if length != field.payload.len() {
        return Err(DecodeError::invalid("non-canonical known scalar"));
    }
    Ok(value)
}
pub(super) fn canonical_bool(field: Field<'_>) -> Result<bool, DecodeError> {
    match canonical_value(field)? {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid("boolean is not zero or one")),
    }
}
