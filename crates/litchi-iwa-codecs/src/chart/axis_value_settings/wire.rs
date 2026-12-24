use super::{
    Budget, DecodeError, DecodeLimit, INDEX_FIELD_COUNT, ROOT_DEPTH, resource_error,
    selected_field_name,
};
use crate::input::{take_exact, take_varint};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct FieldSpan {
    pub(super) number: u32,
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) nested_inner_start: usize,
    pub(super) nested_inner_end: usize,
    pub(super) nested_fields: usize,
    pub(super) nested_max_depth: u32,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct SpanIndex {
    pub(super) selected: [Option<FieldSpan>; INDEX_FIELD_COUNT],
    pub(super) total_fields: usize,
    pub(super) max_depth: u32,
    pub(super) unselected_max_depth: u32,
}

impl SpanIndex {
    pub(super) const EMPTY: Self = Self {
        selected: [None; INDEX_FIELD_COUNT],
        total_fields: 0,
        max_depth: 0,
        unselected_max_depth: ROOT_DEPTH,
    };

    pub(super) fn set(&mut self, slot: usize, span: FieldSpan) -> Result<(), DecodeError> {
        if self.selected[slot].is_some() {
            return Err(DecodeError::duplicate(selected_field_name(slot)));
        }
        self.selected[slot] = Some(span);
        Ok(())
    }
}

#[derive(Clone, Copy, Debug)]
pub(super) struct StrictField<'source> {
    pub(super) number: u32,
    wire_type: buffa::encoding::WireType,
    value: StrictValue<'source>,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) subtree_max_depth: u32,
}

#[derive(Clone, Copy, Debug)]
enum StrictValue<'source> {
    Varint(u64),
    Fixed64(&'source [u8]),
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

impl<'source> StrictField<'source> {
    fn require_wire_type(self, expected: buffa::encoding::WireType) -> Result<(), DecodeError> {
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
        let StrictValue::Varint(value) = self.value else {
            return Err(DecodeError::projection());
        };
        Ok(value)
    }

    pub(super) fn fixed64(self) -> Result<&'source [u8], DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::Fixed64)?;
        let StrictValue::Fixed64(value) = self.value else {
            return Err(DecodeError::projection());
        };
        Ok(value)
    }

    pub(super) fn length_delimited(self) -> Result<&'source [u8], DecodeError> {
        self.require_wire_type(buffa::encoding::WireType::LengthDelimited)?;
        let StrictValue::LengthDelimited(value) = self.value else {
            return Err(DecodeError::projection());
        };
        Ok(value)
    }
}

#[derive(Clone, Copy, Debug)]
pub(super) enum ParseItem<'source> {
    Field(StrictField<'source>),
    EndGroup(u32),
}

pub(super) fn require_canonical_i32(value: u64, field: &'static str) -> Result<i32, DecodeError> {
    let canonical = canonical_varint_len(value);
    let is_negative = value >= 0xffff_ffff_8000_0000;
    if (!is_negative && value > i32::MAX as u64)
        || (is_negative && value < 0xffff_ffff_8000_0000)
        || canonical
            != if is_negative {
                10
            } else {
                canonical_varint_len(value)
            }
    {
        return Err(DecodeError::noncanonical(field));
    }
    if is_negative {
        let signed = value as i64;
        if signed < i32::MIN as i64 {
            return Err(DecodeError::noncanonical(field));
        }
        Ok(signed as i32)
    } else {
        Ok(value as i32)
    }
}

pub(super) fn require_canonical_f64(value: u64, field: &'static str) -> Result<f64, DecodeError> {
    let value = f64::from_bits(value);
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| DecodeError::nonfinite(field))
}

pub(super) fn parse_strict_field<'source>(
    source: &mut &'source [u8],
    origin: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    let (encoded_tag, canonical_key) = take_varint(source)?;
    if !canonical_key {
        return Err(DecodeError::noncanonical("protobuf field key"));
    }
    budget.field()?;
    let (field_number, wire_type) = crate::input::decode_tag(encoded_tag)?;
    let mut value_start = origin.len() - source.len();
    let (value, subtree_max_depth) = match wire_type {
        buffa::encoding::WireType::Varint => {
            let (value, canonical) = take_varint(source)?;
            if !canonical {
                return Err(DecodeError::noncanonical("protobuf varint value"));
            }
            (StrictValue::Varint(value), depth)
        },
        buffa::encoding::WireType::Fixed64 => {
            let bytes = take_exact(source, 8)?;
            (StrictValue::Fixed64(bytes), depth)
        },
        buffa::encoding::WireType::LengthDelimited => {
            let (encoded_length, canonical) = take_varint(source)?;
            if !canonical {
                return Err(DecodeError::noncanonical("length-delimited size"));
            }
            let length = usize::try_from(encoded_length)
                .map_err(|_error| buffa::DecodeError::MessageTooLarge)?;
            value_start = origin.len() - source.len();
            (
                StrictValue::LengthDelimited(take_exact(source, length)?),
                depth,
            )
        },
        buffa::encoding::WireType::StartGroup => {
            let child_depth = depth.checked_add(1).ok_or_else(|| {
                resource_error(DecodeLimit::Nesting {
                    observed: u32::MAX,
                    maximum: budget.options.recursion_limit,
                })
            })?;
            budget.observe_depth(child_depth)?;
            (
                StrictValue::Group,
                skip_strict_group(source, origin, field_number, child_depth, budget)?,
            )
        },
        buffa::encoding::WireType::EndGroup => return Ok(Some(ParseItem::EndGroup(field_number))),
        buffa::encoding::WireType::Fixed32 => {
            take_exact(source, 4)?;
            (StrictValue::Fixed32, depth)
        },
        _ => return Err(buffa::DecodeError::InvalidWireType((encoded_tag & 7) as u32).into()),
    };
    let value_end = origin.len() - source.len();
    Ok(Some(ParseItem::Field(StrictField {
        number: field_number,
        wire_type,
        value,
        value_start,
        value_end,
        subtree_max_depth,
    })))
}

pub(super) fn next_strict_field<'source>(
    source: &mut &'source [u8],
    origin: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<StrictField<'source>>, DecodeError> {
    match parse_strict_field(source, origin, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(number)) => {
            Err(buffa::DecodeError::InvalidEndGroup(number).into())
        },
        None => Ok(None),
    }
}

fn skip_strict_group<'source>(
    source: &mut &'source [u8],
    origin: &'source [u8],
    expected_field_number: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<u32, DecodeError> {
    let mut max_depth = depth;
    loop {
        match parse_strict_field(source, origin, budget, depth)? {
            Some(ParseItem::Field(field)) => {
                max_depth = max_depth.max(field.subtree_max_depth);
            },
            Some(ParseItem::EndGroup(number)) if number == expected_field_number => {
                return Ok(max_depth);
            },
            Some(ParseItem::EndGroup(number)) => {
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            },
            None => return Err(buffa::DecodeError::UnexpectedEof.into()),
        }
    }
}

fn canonical_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
