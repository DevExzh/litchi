use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_FIELD_NUMBER, MAX_RECURSION,
    MIN_SIGN_EXTENDED_I32, ReferenceSnapshot, str,
};
use litchi_iwa_protos::buffa_numbers_sheet_order_generated::LitchiIwaProjection as reference_projection;

pub(super) fn encode_key(output: &mut Vec<u8>, field: u32, wire: u8) {
    encode_varint(output, (u64::from(field) << 3) | u64::from(wire));
}

pub(super) fn encode_varint(output: &mut Vec<u8>, mut value: u64) {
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

pub(super) fn encode_varint_array(output: &mut [u8], mut value: u64) -> usize {
    let mut index = 0usize;
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output[index] = byte;
        index += 1;
        if value == 0 {
            return index;
        }
    }
}

pub(super) fn fallible_copy<T: Copy>(source: &[T]) -> Result<Vec<T>, DecodeError> {
    let mut output = Vec::new();
    reserve_exact(&mut output, source.len())?;
    output.extend_from_slice(source);
    Ok(output)
}

pub(super) fn reserve_exact<T>(output: &mut Vec<T>, additional: usize) -> Result<(), DecodeError> {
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

pub(crate) struct Budget {
    pub(crate) options: DecodeOptions,
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    reference_bytes: usize,
    text_bytes: usize,
}

impl Budget {
    pub(crate) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_bytes = usize::try_from(buffa::MAX_MESSAGE_BYTES)
            .map_err(|_conversion| DecodeError::invalid())?;
        if options.max_message_bytes > hard_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_bytes,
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
            references: 0,
            reference_bytes: 0,
            text_bytes: 0,
        })
    }

    pub(crate) fn message(&mut self, source: &[u8], depth: u32) -> Result<(), DecodeError> {
        if source.len() > self.options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: self.options.max_message_bytes,
            }));
        }
        self.observe_depth(depth)?;
        self.work(source.len())
    }

    pub(crate) fn field(&mut self) -> Result<(), DecodeError> {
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

    pub(crate) fn work(&mut self, amount: usize) -> Result<(), DecodeError> {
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

    fn reference(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self
            .references
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_references {
            return Err(DecodeError::limited(DecodeLimit::References {
                observed,
                maximum: self.options.max_references,
            }));
        }
        self.references = observed;
        self.reference_bytes = self
            .reference_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        Ok(())
    }

    fn text(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self
            .text_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed,
                maximum: self.options.max_text_bytes,
            }));
        }
        self.text_bytes = observed;
        Ok(())
    }

    pub(crate) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(crate) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            reference_bytes: self.reference_bytes,
            text_bytes: self.text_bytes,
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Field<'source> {
    pub(crate) number: u32,
    wire_type: u8,
    value: Value<'source>,
}

impl<'source> Field<'source> {
    pub(crate) fn varint(self) -> Result<u64, DecodeError> {
        match self.value {
            Value::Varint { value, canonical } if self.wire_type == 0 && canonical => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    pub(crate) fn fixed32(self) -> Result<u32, DecodeError> {
        match self.value {
            Value::Fixed32(value) if self.wire_type == 5 => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    pub(crate) fn bytes(self) -> Result<&'source [u8], DecodeError> {
        match self.value {
            Value::Bytes(value) if self.wire_type == 2 => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }
}

#[derive(Debug, Clone, Copy)]
enum Value<'source> {
    Varint { value: u64, canonical: bool },
    Fixed64,
    Bytes(&'source [u8]),
    Group,
    Fixed32(u32),
}

enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

pub(crate) fn next_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'source>>, DecodeError> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(DecodeError::invalid()),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    budget.field()?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_conversion| DecodeError::invalid())?;
    let wire_type = u8::try_from(tag & 7).map_err(|_conversion| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let value = match wire_type {
        0 => {
            let (value, canonical) = take_varint_relaxed(source)?;
            Value::Varint { value, canonical }
        },
        1 => {
            let _ = take(source, 8)?;
            Value::Fixed64
        },
        2 => {
            let length = usize::try_from(take_varint(source)?)
                .map_err(|_conversion| DecodeError::invalid())?;
            Value::Bytes(take(source, length)?)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            skip_group(source, number, budget, child_depth)?;
            Value::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => Value::Fixed32(u32::from_le_bytes(
            take(source, 4)?
                .try_into()
                .map_err(|_length| DecodeError::invalid())?,
        )),
        _ => return Err(DecodeError::invalid()),
    };
    Ok(Some(ParseItem::Field(Field {
        number,
        wire_type,
        value,
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_field(source, budget, depth)? {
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
    let (value, canonical) = take_varint_relaxed(source)?;
    if !canonical {
        return Err(DecodeError::invalid());
    }
    Ok(value)
}

/// Read a protobuf varint while retaining whether its value used the minimal
/// encoding. Keys and length prefixes call [`take_varint`] and therefore stay
/// canonical; unknown scalar values use this relaxed route so their original
/// bytes can be copied byte-for-byte by source-authoritative rewrites. Known
/// scalar fields still call `Field::varint`, which rejects the relaxed bit.
fn take_varint_relaxed(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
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
            *source = &original[consumed..];
            return Ok((value, encoded_varint_len(value) == consumed));
        }
    }
    Err(DecodeError::invalid())
}

pub(crate) fn take_canonical_varint(source: &mut &[u8]) -> Result<u64, DecodeError> {
    take_varint(source)
}

pub(super) const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(crate) fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid()),
    }
}

pub(crate) fn canonical_u32(value: u64) -> Result<u32, DecodeError> {
    u32::try_from(value).map_err(|_conversion| DecodeError::invalid())
}

pub(crate) fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if let Ok(positive) = i32::try_from(value) {
        return Ok(positive);
    }
    if value < MIN_SIGN_EXTENDED_I32 {
        return Err(DecodeError::invalid());
    }
    i32::try_from(i64::from_ne_bytes(value.to_ne_bytes()))
        .map_err(|_conversion| DecodeError::invalid())
}

pub(crate) fn scan_opaque_message(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut remaining = source;
    while next_field(&mut remaining, budget, depth)?.is_some() {}
    Ok(())
}

pub(crate) fn decode_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.reference(source.len())?;
    budget.message(source, depth)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut deprecated_type, canonical_int32(field.varint()?)?)?,
            3 => set_once(
                &mut deprecated_is_external,
                canonical_bool(field.varint()?)?,
            )?,
            _ => {},
        }
    }
    let snapshot = ReferenceSnapshot {
        identifier: identifier
            .filter(|identifier| *identifier != 0)
            .ok_or_else(DecodeError::invalid)?,
        deprecated_type,
        deprecated_is_external,
    };
    if snapshot.deprecated_is_external == Some(true) {
        return Err(DecodeError::invalid());
    }
    budget.message(source, depth)?;
    let view: reference_projection::NumbersSheetReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if !view.has_identifier()
        || view.identifier != snapshot.identifier
        || view.deprecated_type != snapshot.deprecated_type
        || view.deprecated_is_external != snapshot.deprecated_is_external
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

/// Decode a storage reference whose selected mutation path requires the
/// canonical one-field form. Legacy reference fields are retained by the
/// general projection for compatibility, but they are not accepted when a
/// prepared owner is about to rewrite the selected reference.
pub(super) fn decode_canonical_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    let snapshot = decode_reference(source, budget, depth)?;
    if snapshot.deprecated_type().is_some() || snapshot.deprecated_is_external().is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub(super) fn default_reference() -> ReferenceSnapshot {
    ReferenceSnapshot {
        identifier: 0,
        deprecated_type: None,
        deprecated_is_external: None,
    }
}

/// Decode a reference used by a compatibility envelope. An empty nested
/// proto2 message is the generated default for an omitted required reference;
/// any non-empty payload still goes through the strict reference decoder.
pub(super) fn decode_reference_compatibility(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.reference(source.len())?;
    budget.message(source, depth)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut deprecated_type, canonical_int32(field.varint()?)?)?,
            3 => set_once(
                &mut deprecated_is_external,
                canonical_bool(field.varint()?)?,
            )?,
            _ => {},
        }
    }
    if deprecated_is_external == Some(true) {
        return Err(DecodeError::invalid());
    }
    Ok(ReferenceSnapshot {
        identifier: identifier.unwrap_or(0),
        deprecated_type,
        deprecated_is_external,
    })
}

pub(super) fn strict_utf8<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<&'source str, DecodeError> {
    let text = str::from_utf8(source).map_err(|_error| DecodeError::invalid())?;
    budget.text(source.len())?;
    Ok(text)
}

pub(super) fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), DecodeError> {
    if slot.is_some() {
        return Err(DecodeError::invalid());
    }
    *slot = Some(value);
    Ok(())
}
