use core::str;

use super::{Budget, InvalidReason, MAX_FIELD_NUMBER, RewriteError};

pub(super) fn varint_field_len(number: u32, value: u64) -> usize {
    encoded_varint_len(u64::from(number) << 3) + encoded_varint_len(value)
}

pub(super) fn length_delimited_field_len(
    number: u32,
    payload: usize,
) -> Result<usize, RewriteError> {
    checked_add(
        encoded_varint_len((u64::from(number) << 3) | 2),
        checked_add(
            encoded_varint_len(
                u64::try_from(payload)
                    .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
            ),
            payload,
        )?,
    )
}

pub(super) fn checked_add(left: usize, right: usize) -> Result<usize, RewriteError> {
    left.checked_add(right)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

pub(super) fn repeated_counter(measured: usize, current: usize) -> Result<usize, RewriteError> {
    current
        .checked_sub(measured)
        .and_then(|delta| current.checked_add(delta))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))
}

pub(super) fn put_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    put_key(output, number, 0);
    put_varint(output, value);
}

/// Append to an already exactly-sized candidate without allowing an implicit
/// `Vec` growth.  A sizing/rewrite disagreement is an atomic allocation
/// error, not a silent capacity expansion after preflight.
pub(super) fn checked_append(output: &mut Vec<u8>, bytes: &[u8]) -> Result<(), RewriteError> {
    let required = output
        .len()
        .checked_add(bytes.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if required > output.capacity() {
        return Err(RewriteError::allocation(required));
    }
    output.extend_from_slice(bytes);
    Ok(())
}

pub(super) fn checked_put_key(
    output: &mut Vec<u8>,
    number: u32,
    wire: u8,
) -> Result<(), RewriteError> {
    checked_put_varint(output, (u64::from(number) << 3) | u64::from(wire))
}

pub(super) fn checked_put_varint(output: &mut Vec<u8>, value: u64) -> Result<(), RewriteError> {
    let required = output
        .len()
        .checked_add(encoded_varint_len(value))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if required > output.capacity() {
        return Err(RewriteError::allocation(required));
    }
    put_varint(output, value);
    Ok(())
}

pub(super) fn checked_put_varint_field(
    output: &mut Vec<u8>,
    number: u32,
    value: u64,
) -> Result<(), RewriteError> {
    checked_put_key(output, number, 0)?;
    checked_put_varint(output, value)
}

pub(super) fn put_key(output: &mut Vec<u8>, number: u32, wire: u8) {
    put_varint(output, (u64::from(number) << 3) | u64::from(wire));
}

pub(super) fn put_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = value.to_le_bytes()[0] & 0x7f;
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

#[derive(Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    pub(super) wire: u8,
    value: Value<'source>,
    pub(super) raw: &'source [u8],
}

impl<'source> Field<'source> {
    pub(super) fn varint(self) -> Result<u64, RewriteError> {
        match self.value {
            Value::Varint(value, encoded_len)
                if self.wire == 0 && encoded_varint_len(value) == encoded_len =>
            {
                Ok(value)
            },
            _ => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
        }
    }
    pub(super) fn bytes(self) -> Result<&'source [u8], RewriteError> {
        match self.value {
            Value::Bytes(value) if self.wire == 2 => Ok(value),
            _ => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
        }
    }
}

#[derive(Clone, Copy)]
enum Value<'source> {
    Varint(u64, usize),
    Fixed64,
    Bytes(&'source [u8]),
    Group,
    Fixed32,
}
enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

pub(super) fn next_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'source>>, RewriteError> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, RewriteError> {
    if source.is_empty() {
        return Ok(None);
    }
    let original = *source;
    budget.depth(depth)?;
    budget.field()?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let wire = u8::try_from(tag & 7)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    let value = match wire {
        0 => {
            let (value, encoded_len) = take_varint_relaxed(source)?;
            Value::Varint(value, encoded_len)
        },
        1 => {
            take(source, 8)?;
            Value::Fixed64
        },
        2 => {
            let length = usize::try_from(take_varint(source)?)
                .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
            Value::Bytes(take(source, length)?)
        },
        3 => {
            let child = depth
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            skip_group(source, number, budget, child)?;
            Value::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            take(source, 4)?;
            Value::Fixed32
        },
        _ => return Err(RewriteError::invalid(InvalidReason::MalformedWire)),
    };
    let consumed = original.len() - source.len();
    Ok(Some(ParseItem::Field(Field {
        number,
        wire,
        value,
        raw: &original[..consumed],
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    loop {
        match parse_field(source, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(_)) | None => {
                return Err(RewriteError::invalid(InvalidReason::MalformedWire));
            },
        }
    }
}

fn take<'source>(source: &mut &'source [u8], amount: usize) -> Result<&'source [u8], RewriteError> {
    if source.len() < amount {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    let (selected, rest) = source.split_at(amount);
    *source = rest;
    Ok(selected)
}

pub(super) fn take_varint(source: &mut &[u8]) -> Result<u64, RewriteError> {
    let (value, consumed) = take_varint_relaxed(source)?;
    if encoded_varint_len(value) != consumed {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(value)
}

fn take_varint_relaxed(source: &mut &[u8]) -> Result<(u64, usize), RewriteError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original
            .get(index)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if index == 9 && byte > 1 {
            return Err(RewriteError::invalid(InvalidReason::MalformedWire));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, consumed));
        }
    }
    Err(RewriteError::invalid(InvalidReason::MalformedWire))
}

const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(super) fn canonical_bool(value: u64) -> Result<bool, RewriteError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
    }
}

pub(super) fn strict_utf8(source: &[u8]) -> Result<&str, RewriteError> {
    str::from_utf8(source).map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))
}

pub(super) fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), RewriteError> {
    if slot.is_some() {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    *slot = Some(value);
    Ok(())
}
