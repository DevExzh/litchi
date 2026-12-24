//! Protobuf framing shared by the record codecs. Each codec charges its own
//! budget between reading a field key and validating the tag.

use buffa::{DecodeError, encoding::WireType};

/// Read a varint and report minimal encoding. On failure the cursor stays put.
#[inline(always)]
pub(crate) fn take_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let (&first, remaining) = source.split_first().ok_or(DecodeError::UnexpectedEof)?;
    if first < 0x80 {
        *source = remaining;
        return Ok((u64::from(first), true));
    }
    take_multibyte_varint(source, first)
}

fn take_multibyte_varint(source: &mut &[u8], first: u8) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = u64::from(first & 0x7f);
    for index in 1..10usize {
        let byte = *original.get(index).ok_or(DecodeError::UnexpectedEof)?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::VarintTooLong);
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            *source = &original[index + 1..];
            // A zero final group is redundant on every multibyte varint.
            return Ok((value, byte != 0));
        }
    }
    Err(DecodeError::VarintTooLong)
}

/// Some readers consume every inspected byte even on truncation or overflow.
pub(crate) fn take_varint_consuming(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    take_varint(source).inspect_err(|_| *source = &source[source.len().min(10)..])
}

/// Strict readers leave even a complete nonminimal varint unconsumed.
pub(crate) fn take_canonical_varint(source: &mut &[u8]) -> Option<u64> {
    let mut remaining = *source;
    let (value, true) = take_varint(&mut remaining).ok()? else {
        return None;
    };
    *source = remaining;
    Some(value)
}

pub(crate) fn take_exact<'source>(
    source: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    let (selected, remaining) = source
        .split_at_checked(length)
        .ok_or(DecodeError::UnexpectedEof)?;
    *source = remaining;
    Ok(selected)
}

pub(crate) fn decode_tag(encoded: u64) -> Result<(u32, WireType), DecodeError> {
    let tag = u32::try_from(encoded).map_err(|_| DecodeError::InvalidFieldNumber)?;
    let number = tag >> 3;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(DecodeError::InvalidFieldNumber);
    }
    Ok((number, WireType::from_u32(tag & 7)?))
}

/// Key canonicality is checked by the caller before charging the field.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Canonicality {
    Strict,
    AllowVarint,
    Report,
}

#[derive(Clone, Copy, Debug)]
pub(crate) enum StrictValue<'source> {
    Varint(u64),
    Fixed64,
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Debug)]
pub(crate) struct Field<'source> {
    pub(crate) number: u32,
    pub(crate) wire_type: WireType,
    pub(crate) value: StrictValue<'source>,
    pub(crate) canonical: bool,
}

#[derive(Debug)]
pub(crate) enum FieldError {
    Wire(DecodeError),
    Noncanonical(&'static str),
}

impl From<DecodeError> for FieldError {
    fn from(error: DecodeError) -> Self {
        Self::Wire(error)
    }
}

impl FieldError {
    pub(crate) fn into_codec<E: From<DecodeError>>(self, noncanonical: fn(&'static str) -> E) -> E {
        match self {
            Self::Wire(error) => error.into(),
            Self::Noncanonical(label) => noncanonical(label),
        }
    }
}

/// Decode a charged field. The caller handles group boundaries and depth limits.
// Specialize the canonicality checks and keep the decoded field in the caller.
#[inline(always)]
pub(crate) fn parse_strict_field<'source>(
    source: &mut &'source [u8],
    encoded_tag: u64,
    policy: Canonicality,
) -> Result<Field<'source>, FieldError> {
    let (number, wire_type) = decode_tag(encoded_tag)?;
    let (value, canonical) = match wire_type {
        WireType::Varint => {
            let (value, canonical) = take_varint(source)?;
            if !canonical && policy == Canonicality::Strict {
                return Err(FieldError::Noncanonical("protobuf varint value"));
            }
            (StrictValue::Varint(value), canonical)
        },
        WireType::Fixed64 => {
            take_exact(source, 8)?;
            (StrictValue::Fixed64, true)
        },
        WireType::LengthDelimited => {
            let (encoded_length, canonical) = take_varint(source)?;
            if !canonical && policy != Canonicality::Report {
                return Err(FieldError::Noncanonical("length-delimited size"));
            }
            let length =
                usize::try_from(encoded_length).map_err(|_| DecodeError::MessageTooLarge)?;
            (
                StrictValue::LengthDelimited(take_exact(source, length)?),
                canonical,
            )
        },
        WireType::StartGroup | WireType::EndGroup => (StrictValue::Group, true),
        WireType::Fixed32 => {
            take_exact(source, 4)?;
            (StrictValue::Fixed32, true)
        },
        _ => return Err(DecodeError::InvalidWireType((encoded_tag & 7) as u32).into()),
    };
    Ok(Field {
        number,
        wire_type,
        value,
        canonical,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn malformed_varints_leave_cursor_at_start() {
        for original in [&[0x80][..], &[0xff; 11]] {
            let mut source = original;
            assert!(matches!(
                (source.len(), take_varint(&mut source)),
                (1, Err(DecodeError::UnexpectedEof)) | (11, Err(DecodeError::VarintTooLong))
            ));
            assert_eq!(source, original);
        }
    }

    #[test]
    fn tenth_group_distinguishes_maximum_from_padding() {
        let mut encoded = [0xff; 10];
        encoded[9] = 1;
        assert_eq!(take_varint(&mut &encoded[..]).unwrap(), (u64::MAX, true));
        encoded[9] = 0;
        assert_eq!(
            take_varint(&mut &encoded[..]).unwrap(),
            (u64::MAX >> 1, false)
        );
    }

    #[test]
    fn consuming_reader_stops_after_tenth_byte() {
        let mut source = &[0xff; 11][..];
        assert!(take_varint_consuming(&mut source).is_err());
        assert_eq!(source, &[0xff]);
        assert!(take_varint_consuming(&mut source).is_err());
        assert!(source.is_empty());
    }

    #[test]
    fn strict_reader_rejects_nonminimal_value_without_advancing() {
        let mut source = &[0x81, 0, 7][..];
        assert_eq!(take_canonical_varint(&mut source), None);
        assert_eq!(take_varint(&mut source).unwrap(), (1, false));
        assert_eq!(take_canonical_varint(&mut source), Some(7));
    }

    #[test]
    fn short_fixed_width_read_preserves_cursor() {
        let mut source = &[1, 2][..];
        assert!(matches!(
            take_exact(&mut source, 4),
            Err(DecodeError::UnexpectedEof)
        ));
        assert_eq!(source, &[1, 2]);
    }

    #[test]
    fn invalid_field_number_precedes_invalid_wire_type() {
        for key in [7, u64::MAX] {
            assert!(matches!(
                decode_tag(key),
                Err(DecodeError::InvalidFieldNumber)
            ));
        }
        assert!(matches!(
            decode_tag(15),
            Err(DecodeError::InvalidWireType(7))
        ));
    }

    #[test]
    fn field_policy_preserves_length_error_precedence() {
        let short = [0x81, 0];
        for policy in [Canonicality::Strict, Canonicality::AllowVarint] {
            assert!(matches!(
                parse_strict_field(&mut &short[..], 10, policy),
                Err(FieldError::Noncanonical("length-delimited size"))
            ));
        }
        assert!(matches!(
            parse_strict_field(&mut &short[..], 10, Canonicality::Report),
            Err(FieldError::Wire(DecodeError::UnexpectedEof))
        ));
        assert!(
            !parse_strict_field(&mut &short[..], 8, Canonicality::AllowVarint)
                .unwrap()
                .canonical
        );
        assert!(matches!(
            parse_strict_field(&mut &short[..], 8, Canonicality::Strict),
            Err(FieldError::Noncanonical("protobuf varint value"))
        ));
    }
}
