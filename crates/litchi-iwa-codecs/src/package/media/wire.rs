use core::str;

use super::{DecodeError, InvalidReason, MAX_FIELD_NUMBER};

#[derive(Clone, Copy)]
pub(super) struct WireField {
    pub(super) number: u32,
    pub(super) wire_type: u8,
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) payload_start: usize,
    pub(super) payload_end: usize,
}

impl WireField {
    pub(super) fn payload(self, source: &[u8]) -> &[u8] {
        &source[self.payload_start..self.payload_end]
    }
}

pub(super) fn encoded_len(value: u64) -> usize {
    let significant_bits = u64::BITS - value.leading_zeros();
    let groups = significant_bits.saturating_add(6) / 7;
    usize::try_from(groups.max(1)).unwrap_or(10)
}

pub(super) fn decode_varint(source: &[u8], offset: usize) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    let mut index = offset;
    let mut shift = 0u32;
    while shift < 64 {
        let byte = *source
            .get(index)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        index = index
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if shift == 63 && byte > 1 {
            return Err(DecodeError::invalid(InvalidReason::MalformedWire));
        }
        value |= u64::from(byte & 0x7f) << shift;
        if byte & 0x80 == 0 {
            if index - offset != encoded_len(value) {
                return Err(DecodeError::invalid(InvalidReason::MalformedWire));
            }
            return Ok((value, index));
        }
        shift += 7;
    }
    Err(DecodeError::invalid(InvalidReason::MalformedWire))
}

pub(super) fn next_field(source: &[u8], offset: usize) -> Result<Option<WireField>, DecodeError> {
    if offset == source.len() {
        return Ok(None);
    }
    let start = offset;
    let (key, after_key) = decode_varint(source, offset)?;
    let number = u32::try_from(key >> 3)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    let wire_type = u8::try_from(key & 7)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if number == 0 || number > MAX_FIELD_NUMBER || matches!(wire_type, 3 | 4) {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    let (payload_start, payload_end) = match wire_type {
        0 => {
            let (_, end) = decode_varint(source, after_key)?;
            (after_key, end)
        },
        1 => {
            let end = after_key
                .checked_add(8)
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
            if end > source.len() {
                return Err(DecodeError::invalid(InvalidReason::MalformedWire));
            }
            (after_key, end)
        },
        2 => {
            let (length, payload) = decode_varint(source, after_key)?;
            let length = usize::try_from(length)
                .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
            let end = payload
                .checked_add(length)
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
            if end > source.len() {
                return Err(DecodeError::invalid(InvalidReason::MalformedWire));
            }
            (payload, end)
        },
        5 => {
            let end = after_key
                .checked_add(4)
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
            if end > source.len() {
                return Err(DecodeError::invalid(InvalidReason::MalformedWire));
            }
            (after_key, end)
        },
        _ => return Err(DecodeError::invalid(InvalidReason::MalformedWire)),
    };
    Ok(Some(WireField {
        number,
        wire_type,
        start,
        end: payload_end,
        payload_start,
        payload_end,
    }))
}

pub(super) fn fields<'a>(source: &'a [u8]) -> FieldIter<'a> {
    FieldIter { source, offset: 0 }
}

pub(super) struct FieldIter<'a> {
    source: &'a [u8],
    offset: usize,
}

impl Iterator for FieldIter<'_> {
    type Item = Result<WireField, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        match next_field(self.source, self.offset) {
            Ok(Some(field)) => {
                self.offset = field.end;
                Some(Ok(field))
            },
            Ok(None) => None,
            Err(error) => {
                self.offset = self.source.len();
                Some(Err(error))
            },
        }
    }
}

pub(super) fn varint(source: &[u8], field: WireField) -> Result<u64, DecodeError> {
    if field.wire_type != 0 {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    let (value, end) = decode_varint(source, field.payload_start)?;
    if end != field.payload_end {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    Ok(value)
}

pub(super) fn bytes(source: &[u8], field: WireField) -> Result<&[u8], DecodeError> {
    if field.wire_type != 2 {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    Ok(field.payload(source))
}

pub(super) fn utf8(source: &[u8], field: WireField) -> Result<&str, DecodeError> {
    str::from_utf8(bytes(source, field)?)
        .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidName))
}
