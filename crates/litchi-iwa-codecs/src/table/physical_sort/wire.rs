use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, FieldSpan, MAX_FIELD_NUMBER,
    MAX_RECURSION, RewriteRequirements,
};

pub(super) fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), DecodeError> {
    if slot.replace(value).is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn validate_requirements(
    requirements: RewriteRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    if requirements.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if requirements.fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.records > options.max_records {
        return Err(DecodeError::limited(DecodeLimit::Records {
            observed: requirements.records,
            maximum: options.max_records,
        }));
    }
    if requirements.elements > options.max_elements {
        return Err(DecodeError::limited(DecodeLimit::Elements {
            observed: requirements.elements,
            maximum: options.max_elements,
        }));
    }
    let scratch = requirements
        .records
        .checked_mul(size_of::<FieldSpan>())
        .and_then(|bytes| {
            requirements
                .elements
                .checked_mul(size_of_u32())
                .and_then(|elements| bytes.checked_add(elements))
        })
        .ok_or_else(DecodeError::invalid)?;
    if scratch > options.max_scratch_bytes {
        return Err(DecodeError::limited(DecodeLimit::ScratchBytes {
            observed: scratch,
            maximum: options.max_scratch_bytes,
        }));
    }
    Ok(())
}

const fn size_of_u32() -> usize {
    size_of::<u32>()
}

pub(super) fn rewrite_work_upper_bound(
    source_bytes: usize,
    output_bytes: usize,
    record_count: usize,
    edit_count: usize,
    changed_row_bytes: usize,
) -> Result<usize, DecodeError> {
    source_bytes
        .checked_add(output_bytes)
        .and_then(|work| work.checked_add(record_count))
        .and_then(|work| work.checked_add(edit_count))
        .and_then(|work| work.checked_add(changed_row_bytes))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn nested_varint_rewrite_sizes(
    payload_len: usize,
    original_index_len: usize,
    replacement_index_len: usize,
) -> Result<(usize, usize, usize), DecodeError> {
    let new_payload_len = payload_len
        .checked_add(replacement_index_len)
        .and_then(|value| value.checked_sub(original_index_len))
        .ok_or_else(DecodeError::invalid)?;
    let original_length =
        encoded_varint_len(u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?);
    let replacement_length =
        encoded_varint_len(u64::try_from(new_payload_len).map_err(|_| DecodeError::invalid())?);
    Ok((new_payload_len, original_length, replacement_length))
}

pub(super) fn replace_size_parts(
    current: usize,
    original: [usize; 2],
    replacement: [usize; 2],
) -> Result<usize, DecodeError> {
    let original_total = original[0]
        .checked_add(original[1])
        .ok_or_else(DecodeError::invalid)?;
    let replacement_total = replacement[0]
        .checked_add(replacement[1])
        .ok_or_else(DecodeError::invalid)?;
    if replacement_total >= original_total {
        current
            .checked_add(replacement_total - original_total)
            .ok_or_else(DecodeError::invalid)
    } else {
        current
            .checked_sub(original_total - replacement_total)
            .ok_or_else(DecodeError::invalid)
    }
}

pub(super) fn try_reserve_exact<T>(
    output: &mut Vec<T>,
    additional: usize,
) -> Result<(), DecodeError> {
    let requested = output
        .len()
        .checked_add(additional)
        .ok_or_else(DecodeError::invalid)?;
    output
        .try_reserve_exact(additional)
        .map_err(|_| DecodeError::limited(DecodeLimit::Allocation { requested }))?;
    if output.capacity() != requested {
        return Err(DecodeError::limited(DecodeLimit::Allocation { requested }));
    }
    Ok(())
}

pub(super) fn append_replaced_varint_field(
    output: &mut Vec<u8>,
    original: &[u8],
    span: FieldSpan,
    replacement: u32,
) -> Result<(), DecodeError> {
    let local_value_start = span
        .value_start
        .checked_sub(span.start)
        .ok_or_else(DecodeError::invalid)?;
    let local_value_end = span
        .value_end
        .checked_sub(span.start)
        .ok_or_else(DecodeError::invalid)?;
    if local_value_end > original.len() || local_value_start > local_value_end {
        return Err(DecodeError::invalid());
    }
    output.extend_from_slice(&original[..local_value_start]);
    encode_varint(output, u64::from(replacement));
    output.extend_from_slice(&original[local_value_end..]);
    Ok(())
}

pub(super) fn append_replaced_length_delimited_field(
    output: &mut Vec<u8>,
    field_number: u32,
    source: &[u8],
    index_field: FieldSpan,
    replacement: u32,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let local_value_start = index_field
        .value_start
        .checked_sub(index_field.start)
        .ok_or_else(DecodeError::invalid)?;
    let local_value_end = index_field
        .value_end
        .checked_sub(index_field.start)
        .ok_or_else(DecodeError::invalid)?;
    if local_value_end > source.len() || local_value_start > local_value_end {
        return Err(DecodeError::invalid());
    }
    let original_index_len = local_value_end
        .checked_sub(local_value_start)
        .ok_or_else(DecodeError::invalid)?;
    let (new_payload_len, _, _) = nested_varint_rewrite_sizes(
        source.len(),
        original_index_len,
        encoded_varint_len(u64::from(replacement)),
    )?;
    if new_payload_len > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: new_payload_len,
            maximum: options.max_message_bytes,
        }));
    }
    encode_varint(output, (u64::from(field_number) << 3) | 2);
    encode_varint(
        output,
        u64::try_from(new_payload_len).map_err(|_| DecodeError::invalid())?,
    );
    output.extend_from_slice(&source[..local_value_start]);
    encode_varint(output, u64::from(replacement));
    output.extend_from_slice(&source[local_value_end..]);
    Ok(())
}

fn encode_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

pub(super) const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(super) fn canonical_u32(value: u64) -> Result<u32, DecodeError> {
    u32::try_from(value).map_err(|_| DecodeError::invalid())
}

pub(super) fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid()),
    }
}

pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) records: usize,
    pub(super) elements: usize,
    pub(super) has_unknown_fields: bool,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_limit =
            usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?;
        if options.max_message_bytes > hard_limit {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_limit,
            }));
        }
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION,
            }));
        }
        Ok(Self {
            options,
            source_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            records: 0,
            elements: 0,
            has_unknown_fields: false,
        })
    }

    pub(super) fn mark_unknown_field(&mut self) {
        self.has_unknown_fields = true;
    }

    #[must_use]
    pub(super) const fn has_unknown_fields(&self) -> bool {
        self.has_unknown_fields
    }

    pub(super) fn message(&mut self, source: &[u8], depth: u32) -> Result<(), DecodeError> {
        if source.len() > self.options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: self.options.max_message_bytes,
            }));
        }
        self.observe_depth(depth)?;
        self.work(source.len())
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    fn work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .work_bytes
            .checked_add(amount)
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

    pub(super) fn records(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .records
            .checked_add(amount)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_records {
            return Err(DecodeError::limited(DecodeLimit::Records {
                observed,
                maximum: self.options.max_records,
            }));
        }
        self.records = observed;
        Ok(())
    }

    pub(super) fn element(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .elements
            .checked_add(amount)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_elements {
            return Err(DecodeError::limited(DecodeLimit::Elements {
                observed,
                maximum: self.options.max_elements,
            }));
        }
        self.elements = observed;
        Ok(())
    }

    fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            records: self.records,
            elements: self.elements,
        }
    }
}

#[derive(Clone, Copy)]
enum Value<'source> {
    Varint(u64),
    Fixed64,
    Bytes(&'source [u8]),
    Group,
    Fixed32(u32),
}

#[derive(Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    wire_type: u8,
    value: Value<'source>,
    pub(super) span: FieldSpan,
}

impl<'source> Field<'source> {
    pub(super) fn varint(self) -> Result<u64, DecodeError> {
        match (self.wire_type, self.value) {
            (0, Value::Varint(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    pub(super) fn fixed32(self) -> Result<u32, DecodeError> {
        match (self.wire_type, self.value) {
            (5, Value::Fixed32(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    pub(super) fn bytes(self) -> Result<&'source [u8], DecodeError> {
        match (self.wire_type, self.value) {
            (2, Value::Bytes(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }
}

enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

pub(super) fn next_field<'source>(
    source: &mut &'source [u8],
    root_len: usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'source>>, DecodeError> {
    match parse_field(source, root_len, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(DecodeError::invalid()),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    root_len: usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    budget.field()?;
    let start = root_len
        .checked_sub(source.len())
        .ok_or_else(DecodeError::invalid)?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_| DecodeError::invalid())?;
    let wire_type = u8::try_from(tag & 7).map_err(|_| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let value_start;
    let value = match wire_type {
        0 => {
            value_start = root_len
                .checked_sub(source.len())
                .ok_or_else(DecodeError::invalid)?;
            let value = take_varint(source)?;
            Value::Varint(value)
        },
        1 => {
            value_start = root_len
                .checked_sub(source.len())
                .ok_or_else(DecodeError::invalid)?;
            let _ = take(source, 8)?;
            Value::Fixed64
        },
        2 => {
            let length =
                usize::try_from(take_varint(source)?).map_err(|_| DecodeError::invalid())?;
            value_start = root_len
                .checked_sub(source.len())
                .ok_or_else(DecodeError::invalid)?;
            Value::Bytes(take(source, length)?)
        },
        3 => {
            value_start = root_len
                .checked_sub(source.len())
                .ok_or_else(DecodeError::invalid)?;
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            skip_group(source, number, root_len, budget, child_depth)?;
            Value::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            value_start = root_len
                .checked_sub(source.len())
                .ok_or_else(DecodeError::invalid)?;
            Value::Fixed32(u32::from_le_bytes(
                take(source, 4)?
                    .try_into()
                    .map_err(|_| DecodeError::invalid())?,
            ))
        },
        _ => return Err(DecodeError::invalid()),
    };
    let end = root_len
        .checked_sub(source.len())
        .ok_or_else(DecodeError::invalid)?;
    Ok(Some(ParseItem::Field(Field {
        number,
        wire_type,
        value,
        span: FieldSpan {
            start,
            end,
            value_start,
            value_end: end,
        },
    })))
}

fn skip_group(
    source: &mut &'_ [u8],
    expected: u32,
    root_len: usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_field(source, root_len, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(_)) | None => return Err(DecodeError::invalid()),
        }
    }
}

fn take<'source>(source: &mut &'source [u8], amount: usize) -> Result<&'source [u8], DecodeError> {
    if source.len() < amount {
        return Err(DecodeError::invalid());
    }
    let (selected, remaining) = source.split_at(amount);
    *source = remaining;
    Ok(selected)
}

fn take_varint(source: &mut &[u8]) -> Result<u64, DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or_else(DecodeError::invalid)?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            if encoded_varint_len(value) != consumed {
                return Err(DecodeError::invalid());
            }
            *source = &original[consumed..];
            return Ok(value);
        }
    }
    Err(DecodeError::invalid())
}

// Keep a small in-module test marker as well as the crate-level integration
// tests.  The physical-sort boundary is intentionally source-local: a future
// checker must not be able to mistake an unrelated downstream test for proof
// that this strict parser still rejects malformed mutable roots or still runs
// the private Buffa parity pass.
