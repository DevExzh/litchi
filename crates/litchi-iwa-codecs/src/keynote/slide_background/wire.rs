use super::{
    DecodeError, DecodeErrorKind, DecodeOptions, DecodeReport, MAX_FIELD_NUMBER,
    MIN_SIGN_EXTENDED_INT32, WireResourceLimit,
};

pub(super) struct Budget {
    pub(super) fields: usize,
    work: usize,
    pub(super) max_fields: usize,
    max_work: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work: 0,
            max_fields: options.max_fields,
            max_work: options.max_work_bytes,
            max_depth: 0,
        }
    }

    pub(super) fn charge(
        &mut self,
        source: &[u8],
        options: DecodeOptions,
        depth: u32,
    ) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > options.recursion_limit {
            return Err(DecodeError::resource(WireResourceLimit::Nesting {
                observed: depth,
                maximum: options.recursion_limit,
            }));
        }
        let work = source
            .len()
            .checked_mul(2)
            .and_then(|cost| self.work.checked_add(cost))
            .ok_or_else(DecodeError::projection)?;
        if work > self.max_work {
            return Err(DecodeError {
                kind: DecodeErrorKind::Work {
                    observed: work,
                    maximum: self.max_work,
                },
            });
        }
        self.work = work;
        let mut input = source;
        while let Some(_field) = next_field(&mut input)? {
            let observed = self
                .fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            if observed > self.max_fields {
                return Err(DecodeError {
                    kind: DecodeErrorKind::Field {
                        observed,
                        maximum: self.max_fields,
                    },
                });
            }
            self.fields = observed;
        }
        Ok(())
    }

    pub(super) fn report(&self, input_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes,
            fields: self.fields,
            work_bytes: self.work,
            max_depth: self.max_depth,
        }
    }
}

#[derive(Clone, Copy, Debug)]
enum Value<'source> {
    Varint(u64, bool),
    Fixed32(u32),
    Fixed64,
    Bytes(&'source [u8], bool),
}

#[derive(Clone, Copy, Debug)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    wire: u8,
    value: Value<'source>,
    canonical_key: bool,
}

impl<'source> Field<'source> {
    pub(super) fn varint(self) -> Result<u64, DecodeError> {
        self.require_wire(0)?;
        match self.value {
            Value::Varint(value, canonical) if canonical => Ok(value),
            Value::Varint(_, false) => Err(DecodeError::noncanonical("protobuf varint value")),
            _ => Err(DecodeError::projection()),
        }
    }

    pub(super) fn int32(self) -> Result<i32, DecodeError> {
        let value = self.varint()?;
        if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
            return Err(DecodeError::noncanonical(
                "int32 scalar is not sign-extended",
            ));
        }
        Ok(value as i32)
    }

    pub(super) fn bool(self) -> Result<bool, DecodeError> {
        match self.varint()? {
            0 => Ok(false),
            1 => Ok(true),
            _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
        }
    }

    pub(super) fn bytes(self) -> Result<&'source [u8], DecodeError> {
        self.require_wire(2)?;
        match self.value {
            Value::Bytes(value, canonical) if canonical => Ok(value),
            Value::Bytes(_, false) => Err(DecodeError::noncanonical("length-delimited size")),
            _ => Err(DecodeError::projection()),
        }
    }

    fn fixed32(self) -> Result<u32, DecodeError> {
        self.require_wire(5)?;
        match self.value {
            Value::Fixed32(value) => Ok(value),
            _ => Err(DecodeError::projection()),
        }
    }

    pub(super) fn float(self) -> Result<f32, DecodeError> {
        let value = f32::from_bits(self.fixed32()?);
        if !value.is_finite() {
            return Err(DecodeError::noncanonical("float scalar is not finite"));
        }
        Ok(value)
    }

    fn require_wire(self, expected: u8) -> Result<(), DecodeError> {
        if !self.canonical_key {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        if self.wire != expected {
            return Err(DecodeError::from(buffa::DecodeError::WireTypeMismatch {
                field_number: self.number,
                expected,
                actual: self.wire,
            }));
        }
        Ok(())
    }
}

pub(super) fn next_field<'source>(
    input: &mut &'source [u8],
) -> Result<Option<Field<'source>>, DecodeError> {
    if input.is_empty() {
        return Ok(None);
    }
    let (tag, canonical_key) = take_varint(input)?;
    let tag = u32::try_from(tag).map_err(|_error| buffa::DecodeError::InvalidFieldNumber)?;
    let number = tag >> 3;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(buffa::DecodeError::InvalidFieldNumber.into());
    }
    let wire = (tag & 7) as u8;
    let value = match wire {
        0 => {
            let (value, canonical) = take_varint(input)?;
            Value::Varint(value, canonical)
        },
        1 => {
            take_exact(input, 8)?;
            Value::Fixed64
        },
        2 => {
            let (length, canonical) = take_varint(input)?;
            let length =
                usize::try_from(length).map_err(|_error| buffa::DecodeError::MessageTooLarge)?;
            Value::Bytes(take_exact(input, length)?, canonical)
        },
        3 | 4 => return Err(buffa::DecodeError::InvalidWireType(wire as u32).into()),
        5 => Value::Fixed32(u32::from_le_bytes(
            take_exact(input, 4)?
                .try_into()
                .map_err(|_error| buffa::DecodeError::UnexpectedEof)?,
        )),
        _ => return Err(buffa::DecodeError::InvalidWireType(wire as u32).into()),
    };
    Ok(Some(Field {
        number,
        wire,
        value,
        canonical_key,
    }))
}

fn take_varint(input: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *input;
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
            *input = &original[consumed..];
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
    input: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    if input.len() < length {
        return Err(buffa::DecodeError::UnexpectedEof.into());
    }
    let (selected, remaining) = input.split_at(length);
    *input = remaining;
    Ok(selected)
}

pub(super) fn unique_bit(seen: &mut u16, bit: u8, field: &'static str) -> Result<(), DecodeError> {
    let mask = 1u16
        .checked_shl(u32::from(bit))
        .ok_or_else(DecodeError::projection)?;
    if *seen & mask != 0 {
        return Err(DecodeError::duplicate_singular(field));
    }
    *seen |= mask;
    Ok(())
}

pub(super) fn unique_bit_u8(
    seen: &mut u8,
    bit: u8,
    field: &'static str,
) -> Result<(), DecodeError> {
    let mask = 1u8
        .checked_shl(u32::from(bit))
        .ok_or_else(DecodeError::projection)?;
    if *seen & mask != 0 {
        return Err(DecodeError::duplicate_singular(field));
    }
    *seen |= mask;
    Ok(())
}

pub(super) fn unique_float(
    seen: &mut u16,
    bit: u8,
    field: Field<'_>,
    name: &'static str,
) -> Result<f32, DecodeError> {
    unique_bit(seen, bit, name)?;
    let value = field.float()?;
    if !(0.0..=1.0).contains(&value) {
        return Err(DecodeError::noncanonical("color component outside [0,1]"));
    }
    Ok(value)
}

pub(super) fn bounded_float(field: Field<'_>, context: &'static str) -> Result<f32, DecodeError> {
    let value = field.float()?;
    if !(0.0..=1.0).contains(&value) {
        return Err(DecodeError::noncanonical(context));
    }
    Ok(value)
}

pub(super) fn angle_float(field: Field<'_>) -> Result<f32, DecodeError> {
    let value = field.float()?;
    if !(0.0..std::f32::consts::TAU).contains(&value) {
        return Err(DecodeError::noncanonical("gradient angle outside [0,2π)"));
    }
    Ok(value)
}
