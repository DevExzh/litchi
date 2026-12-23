use super::{DecodeError, MIN_SIGN_EXTENDED_INT32, str};

pub(super) fn mark_singular(
    seen: &mut u32,
    field_number: u32,
    name: &'static str,
) -> Result<(), DecodeError> {
    let bit = 1u32
        .checked_shl(field_number)
        .ok_or_else(|| DecodeError::noncanonical("known field number exceeds presence mask"))?;
    if *seen & bit != 0 {
        return Err(DecodeError::duplicate_singular(name));
    }
    *seen |= bit;
    Ok(())
}

pub(super) fn require_canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}

pub(super) fn require_canonical_int32(value: u64) -> Result<u64, DecodeError> {
    if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical(
            "int32 scalar is not a sign-extended 32-bit value",
        ));
    }
    Ok(value)
}

pub(super) fn decode_int32(value: u64) -> i32 {
    value as i32
}

pub(super) fn utf8(source: &[u8]) -> Result<&str, DecodeError> {
    str::from_utf8(source).map_err(|_error| DecodeError::noncanonical("string field is not UTF-8"))
}

#[derive(Clone, Copy, Debug)]
enum StrictValue<'source> {
    Varint(u64),
    Fixed64(u64),
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32(u32),
}

#[derive(Clone, Copy, Debug)]
pub(super) struct StrictField<'source> {
    pub(super) number: u32,
    pub(super) wire_type: buffa::encoding::WireType,
    value: StrictValue<'source>,
    canonical_key: bool,
    canonical_value: bool,
}

impl<'source> StrictField<'source> {
    fn require_wire_type(self, expected: buffa::encoding::WireType) -> Result<(), DecodeError> {
        if !self.canonical_key {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        if self.wire_type != expected {
            return Err(buffa::DecodeError::WireTypeMismatch {
                field_number: self.number,
                expected: expected as u8,
                actual: self.wire_type as u8,
            }
            .into());
        }
        Ok(())
    }

    pub(super) fn varint(self) -> Result<u64, DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::Varint)?;
        if !self.canonical_value {
            return Err(DecodeError::noncanonical("protobuf varint value"));
        }
        match self.value {
            StrictValue::Varint(value) => Ok(value),
            StrictValue::Fixed64(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group
            | StrictValue::Fixed32(_) => Err(DecodeError::projection()),
        }
    }

    pub(super) fn length_delimited(self) -> Result<&'source [u8], DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::LengthDelimited)?;
        if !self.canonical_value {
            return Err(DecodeError::noncanonical("length-delimited size"));
        }
        match self.value {
            StrictValue::LengthDelimited(value) => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::Fixed64(_)
            | StrictValue::Group
            | StrictValue::Fixed32(_) => Err(DecodeError::projection()),
        }
    }

    pub(super) fn fixed32_bits(self) -> Result<u32, DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::Fixed32)?;
        match self.value {
            StrictValue::Fixed32(value) => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::Fixed64(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group => Err(DecodeError::projection()),
        }
    }

    pub(super) fn fixed64_bits(self) -> Result<u64, DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::Fixed64)?;
        match self.value {
            StrictValue::Fixed64(value) => Ok(value),
            StrictValue::Varint(_)
            | StrictValue::LengthDelimited(_)
            | StrictValue::Group
            | StrictValue::Fixed32(_) => Err(DecodeError::projection()),
        }
    }
}

#[derive(Clone, Debug)]
pub(super) struct StrictFields<'source> {
    remaining: &'source [u8],
    pub(super) recursion_limit: u32,
}

impl<'source> StrictFields<'source> {
    pub(super) const fn new(source: &'source [u8], recursion_limit: u32) -> Self {
        Self {
            remaining: source,
            recursion_limit,
        }
    }

    fn next_field(&mut self) -> Result<Option<StrictField<'source>>, DecodeError> {
        match parse_strict_field(&mut self.remaining, self.recursion_limit)? {
            Some(ParseItem::Field(field)) => Ok(Some(field)),
            Some(ParseItem::EndGroup(number)) => {
                Err(buffa::DecodeError::InvalidEndGroup(number).into())
            },
            None => Ok(None),
        }
    }
}

impl<'source> Iterator for StrictFields<'source> {
    type Item = Result<StrictField<'source>, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        match self.next_field() {
            Ok(Some(field)) => Some(Ok(field)),
            Ok(None) => None,
            Err(error) => {
                self.remaining = &[];
                Some(Err(error))
            },
        }
    }
}

impl std::iter::FusedIterator for StrictFields<'_> {}

#[derive(Clone, Copy, Debug)]
enum ParseItem<'source> {
    Field(StrictField<'source>),
    EndGroup(u32),
}

fn parse_strict_field<'source>(
    source: &mut &'source [u8],
    recursion_limit: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    let (encoded_tag, canonical_key) = take_varint(source)?;
    let raw_tag =
        u32::try_from(encoded_tag).map_err(|_error| buffa::DecodeError::InvalidFieldNumber)?;
    let field_number = raw_tag >> 3;
    if field_number == 0 || field_number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(buffa::DecodeError::InvalidFieldNumber.into());
    }
    let raw_wire_type = raw_tag & 7;
    let wire_type = buffa::encoding::WireType::from_u32(raw_wire_type)?;
    let (value, canonical_value) = match wire_type {
        buffa::encoding::WireType::Varint => {
            let (value, canonical) = take_varint(source)?;
            (StrictValue::Varint(value), canonical)
        },
        buffa::encoding::WireType::Fixed64 => {
            let bytes = take_exact(source, 8)?;
            let bits = u64::from_le_bytes(
                bytes
                    .try_into()
                    .map_err(|_error| buffa::DecodeError::UnexpectedEof)?,
            );
            (StrictValue::Fixed64(bits), true)
        },
        buffa::encoding::WireType::LengthDelimited => {
            let (encoded_length, canonical) = take_varint(source)?;
            let length = usize::try_from(encoded_length)
                .map_err(|_error| buffa::DecodeError::MessageTooLarge)?;
            (
                StrictValue::LengthDelimited(take_exact(source, length)?),
                canonical,
            )
        },
        buffa::encoding::WireType::StartGroup => {
            let child_limit = recursion_limit
                .checked_sub(1)
                .ok_or_else(DecodeError::recursion_limit)?;
            skip_strict_group(source, field_number, child_limit)?;
            (StrictValue::Group, true)
        },
        buffa::encoding::WireType::EndGroup => return Ok(Some(ParseItem::EndGroup(field_number))),
        buffa::encoding::WireType::Fixed32 => {
            let bytes = take_exact(source, 4)?;
            let bits = u32::from_le_bytes(
                bytes
                    .try_into()
                    .map_err(|_error| buffa::DecodeError::UnexpectedEof)?,
            );
            (StrictValue::Fixed32(bits), true)
        },
        _ => return Err(buffa::DecodeError::InvalidWireType(raw_wire_type).into()),
    };
    Ok(Some(ParseItem::Field(StrictField {
        number: field_number,
        wire_type,
        value,
        canonical_key,
        canonical_value,
    })))
}

fn skip_strict_group(
    source: &mut &[u8],
    expected_field_number: u32,
    recursion_limit: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_strict_field(source, recursion_limit)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected_field_number => return Ok(()),
            Some(ParseItem::EndGroup(number)) => {
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            },
            None => return Err(buffa::DecodeError::UnexpectedEof.into()),
        }
    }
}

fn take_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original
            .get(index)
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        if index == 9 && byte > 1 {
            return Err(buffa::DecodeError::VarintTooLong.into());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, canonical_varint_len(value) == consumed));
        }
    }
    Err(buffa::DecodeError::VarintTooLong.into())
}

fn canonical_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn take_exact<'source>(
    source: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    if source.len() < length {
        return Err(buffa::DecodeError::UnexpectedEof.into());
    }
    let (selected, remaining) = source.split_at(length);
    *source = remaining;
    Ok(selected)
}
