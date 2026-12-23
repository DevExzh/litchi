use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_FIELD_NUMBER, MAX_RECURSION_LIMIT,
    MIN_SIGN_EXTENDED_INT32, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work_bytes: source.len(),
            max_depth: 1,
            allocations: 0,
            scratch_bytes: 0,
        }
    }

    pub(super) fn report(self, source_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: source_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    pub(super) fn field(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        let fields = self
            .fields
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if fields > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: fields,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = fields;
        self.max_depth = self.max_depth.max(depth);
        self.charge_work(bytes.max(1))
    }

    pub(super) fn charge_work(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self
            .work_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    fn scratch(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        self.charge_work(bytes)
    }

    pub(super) fn reserve<T>(
        &mut self,
        vector: &mut Vec<T>,
        additional: usize,
        name: &'static str,
    ) -> Result<(), DecodeError> {
        let before = vector.capacity();
        vector
            .try_reserve(additional)
            .map_err(|_| DecodeError::allocation(name))?;
        let after = vector.capacity();
        if after > before {
            self.allocations = self.allocations.saturating_add(1);
            self.scratch(after.saturating_sub(before).saturating_mul(size_of::<T>()))?;
        }
        Ok(())
    }
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let hard_limit =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?;
    if options.max_message_bytes > hard_limit || source.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: source.len().max(options.max_message_bytes),
            maximum: hard_limit.min(options.max_message_bytes),
        }));
    }
    if options.max_depth == 0 || options.max_depth > MAX_RECURSION_LIMIT {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: options.max_depth,
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    if options.max_fields == 0 {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: 1,
            maximum: options.max_fields,
        }));
    }
    Ok(())
}

#[derive(Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    wire: u8,
    canonical_key: bool,
    canonical_value: bool,
    pub(super) raw: &'source [u8],
    value: FieldValue<'source>,
}

#[derive(Clone, Copy)]
enum FieldValue<'source> {
    Varint(u64),
    Bytes(&'source [u8]),
    Other,
}

impl<'source> Field<'source> {
    pub(super) fn varint(self, name: &'static str) -> Result<u64, DecodeError> {
        if self.wire != 0 {
            return Err(DecodeError::wrong_wire(name));
        }
        if !self.canonical_key || !self.canonical_value {
            return Err(DecodeError::noncanonical("field key or varint"));
        }
        match self.value {
            FieldValue::Varint(value) => Ok(value),
            FieldValue::Bytes(_) | FieldValue::Other => Err(DecodeError::projection()),
        }
    }

    pub(super) fn bytes(self, name: &'static str) -> Result<&'source [u8], DecodeError> {
        if self.wire != 2 {
            return Err(DecodeError::wrong_wire(name));
        }
        if !self.canonical_key || !self.canonical_value {
            return Err(DecodeError::noncanonical("field key or length"));
        }
        match self.value {
            FieldValue::Bytes(value) => Ok(value),
            FieldValue::Varint(_) | FieldValue::Other => Err(DecodeError::projection()),
        }
    }
}

pub(super) struct Parser<'source, 'budget> {
    remaining: &'source [u8],
    pub(super) depth: u32,
    pub(super) options: DecodeOptions,
    pub(super) budget: &'budget mut Budget,
}

impl<'source, 'budget> Parser<'source, 'budget> {
    pub(super) fn new(
        source: &'source [u8],
        depth: u32,
        options: DecodeOptions,
        budget: &'budget mut Budget,
    ) -> Result<Self, DecodeError> {
        if depth == 0 || depth > options.max_depth {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: options.max_depth,
            }));
        }
        budget.max_depth = budget.max_depth.max(depth);
        budget.charge_work(source.len())?;
        Ok(Self {
            remaining: source,
            depth,
            options,
            budget,
        })
    }

    pub(super) fn next(&mut self) -> Result<Option<Field<'source>>, DecodeError> {
        if self.remaining.is_empty() {
            return Ok(None);
        }
        let original = self.remaining;
        let item = parse_item(&mut self.remaining, self.depth, self.options, self.budget)?;
        match item {
            ParseItem::Field(field) => {
                let consumed = original.len().saturating_sub(self.remaining.len());
                Ok(Some(Field {
                    raw: &original[..consumed],
                    ..field
                }))
            },
            ParseItem::EndGroup(_) => {
                Err(DecodeError::unsupported("unexpected protobuf end-group"))
            },
        }
    }
}

enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

fn parse_item<'source>(
    input: &mut &'source [u8],
    depth: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParseItem<'source>, DecodeError> {
    let (tag, canonical_key) = take_varint(input)?;
    let number = u32::try_from(tag >> 3).map_err(|_| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let wire = u8::try_from(tag & 7).map_err(|_| DecodeError::invalid())?;
    if wire == 4 {
        budget.field(1, depth)?;
        return Ok(ParseItem::EndGroup(number));
    }
    let canonical_value;
    let value = match wire {
        0 => {
            let (value, canonical) = take_varint(input)?;
            canonical_value = canonical;
            FieldValue::Varint(value)
        },
        1 => {
            let _ = take_exact(input, 8)?;
            canonical_value = true;
            FieldValue::Other
        },
        2 => {
            let (length, canonical) = take_varint(input)?;
            canonical_value = canonical;
            let length = usize::try_from(length).map_err(|_| DecodeError::invalid())?;
            FieldValue::Bytes(take_exact(input, length)?)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            if child_depth > options.max_depth {
                return Err(DecodeError::limited(DecodeLimit::Nesting {
                    observed: child_depth,
                    maximum: options.max_depth,
                }));
            }
            skip_group(input, number, child_depth, options, budget)?;
            canonical_value = true;
            FieldValue::Other
        },
        5 => {
            let _ = take_exact(input, 4)?;
            canonical_value = true;
            FieldValue::Other
        },
        _ => return Err(DecodeError::invalid()),
    };
    let field = Field {
        number,
        wire,
        canonical_key,
        canonical_value,
        raw: &[],
        value,
    };
    // The caller reconstructs the raw span from its original remaining slice.
    budget.field(1, depth)?;
    Ok(ParseItem::Field(field))
}

fn skip_group(
    input: &mut &[u8],
    expected: u32,
    depth: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    loop {
        let item = parse_item(input, depth, options, budget)?;
        match item {
            ParseItem::Field(_) => {},
            ParseItem::EndGroup(number) if number == expected => return Ok(()),
            ParseItem::EndGroup(_) => return Err(DecodeError::invalid()),
        }
    }
}

fn take_exact<'source>(
    input: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    if input.len() < length {
        return Err(DecodeError::invalid());
    }
    let (selected, remaining) = input.split_at(length);
    *input = remaining;
    Ok(selected)
}

fn take_varint(input: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let mut value = 0u64;
    for index in 0..10 {
        let byte = *input.first().ok_or_else(DecodeError::invalid)?;
        *input = &input[1..];
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let canonical = encoded_varint_len(value) == index + 1;
            return Ok((value, canonical));
        }
    }
    Err(DecodeError::invalid())
}

pub(super) fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar")),
    }
}

pub(super) fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if value > i32::MAX as u64 && value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical("int32 scalar"));
    }
    Ok(value as i32)
}
