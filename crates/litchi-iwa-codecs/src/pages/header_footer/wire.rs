use super::{
    DecodeError, DecodeOptions, DecodeReport, MIN_SIGN_EXTENDED_INT32, RewriteReport,
    WireResourceLimit,
};

#[derive(Clone, Copy, Debug)]
pub(super) enum StrictValue<'source> {
    Varint(u64),
    Fixed64,
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Clone, Copy, Debug)]
pub(super) struct StrictField<'source> {
    pub(super) number: u32,
    wire_type: u8,
    pub(super) value: StrictValue<'source>,
    canonical_value: bool,
    pub(super) raw_len: usize,
}

impl<'source> StrictField<'source> {
    fn require_wire(self, expected: u8) -> Result<(), DecodeError> {
        if self.wire_type != expected {
            return Err(DecodeError::from(buffa::DecodeError::WireTypeMismatch {
                field_number: self.number,
                expected,
                actual: self.wire_type,
            }));
        }
        Ok(())
    }

    pub(super) fn varint(self) -> Result<u64, DecodeError> {
        self.require_wire(0)?;
        if !self.canonical_value {
            return Err(DecodeError::noncanonical("protobuf varint value"));
        }
        let StrictValue::Varint(value) = self.value else {
            return Err(DecodeError::projection());
        };
        Ok(value)
    }

    pub(super) fn length_delimited(self) -> Result<&'source [u8], DecodeError> {
        self.require_wire(2)?;
        let StrictValue::LengthDelimited(value) = self.value else {
            return Err(DecodeError::projection());
        };
        Ok(value)
    }
}

#[derive(Clone, Copy, Debug)]
enum ParseItem<'source> {
    Field(StrictField<'source>),
    EndGroup(u32),
}

pub(super) fn next_field<'source>(
    source: &mut &'source [u8],
    recursion_limit: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<StrictField<'source>>, DecodeError> {
    match parse_field(source, recursion_limit, depth, budget)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(number)) => Err(DecodeError::from(
            buffa::DecodeError::InvalidEndGroup(number),
        )),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    recursion_limit: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    let before = *source;
    let (tag, canonical_key) = take_varint(source)?;
    if !canonical_key {
        return Err(DecodeError::noncanonical("protobuf field key"));
    }
    budget.charge_field()?;
    let raw_tag = u32::try_from(tag).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
    let number = raw_tag >> 3;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(DecodeError::from(buffa::DecodeError::InvalidFieldNumber));
    }
    let wire = (raw_tag & 7) as u8;
    let (value, canonical_value) = match wire {
        0 => {
            let (value, canonical) = take_varint(source)?;
            (StrictValue::Varint(value), canonical)
        },
        1 => {
            take_exact(source, 8)?;
            (StrictValue::Fixed64, true)
        },
        2 => {
            let (length, canonical) = take_varint(source)?;
            if !canonical {
                return Err(DecodeError::noncanonical("length-delimited size"));
            }
            let length = usize::try_from(length)
                .map_err(|_| DecodeError::from(buffa::DecodeError::MessageTooLarge))?;
            (
                StrictValue::LengthDelimited(take_exact(source, length)?),
                true,
            )
        },
        3 => {
            let child_limit = recursion_limit.checked_sub(1).ok_or_else(|| {
                DecodeError::limit(WireResourceLimit::Nesting {
                    observed: recursion_limit.saturating_add(1),
                    maximum: recursion_limit,
                })
            })?;
            skip_group(source, number, child_limit, depth.saturating_add(1), budget)?;
            (StrictValue::Group, true)
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            take_exact(source, 4)?;
            (StrictValue::Fixed32, true)
        },
        _ => {
            return Err(DecodeError::from(buffa::DecodeError::InvalidWireType(
                u32::from(wire),
            )));
        },
    };
    Ok(Some(ParseItem::Field(StrictField {
        number,
        wire_type: wire,
        value,
        canonical_value,
        raw_len: before.len() - source.len(),
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    recursion_limit: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    loop {
        match parse_field(source, recursion_limit, depth, budget)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(number)) => {
                return Err(DecodeError::from(buffa::DecodeError::InvalidEndGroup(
                    number,
                )));
            },
            None => return Err(DecodeError::from(buffa::DecodeError::UnexpectedEof)),
        }
    }
}

pub(super) fn require_canonical_bool(value: u64) -> Result<bool, DecodeError> {
    if value > 1 {
        return Err(DecodeError::noncanonical("bool scalar is not zero or one"));
    }
    Ok(value == 1)
}

pub(super) fn require_canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical(
            "int32 scalar is not sign extended",
        ));
    }
    Ok(value as i32)
}

fn take_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original
            .get(index)
            .ok_or_else(|| DecodeError::from(buffa::DecodeError::UnexpectedEof))?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::from(buffa::DecodeError::VarintTooLong));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, encoded_varint_len(value) == consumed));
        }
    }
    Err(DecodeError::from(buffa::DecodeError::VarintTooLong))
}

fn take_exact<'source>(
    source: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    if source.len() < length {
        return Err(DecodeError::from(buffa::DecodeError::UnexpectedEof));
    }
    let (selected, remaining) = source.split_at(length);
    *source = remaining;
    Ok(selected)
}

pub(super) const fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            references: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_references: options.max_references,
            max_depth: 0,
            max_nesting: options.recursion_limit,
            allocations: 0,
            retained_bytes: source.len(),
            scratch_bytes: 0,
        }
    }

    fn charge_field(&mut self) -> Result<(), DecodeError> {
        self.charge_fields(1)
    }

    fn charge_fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(amount);
        if observed > self.max_fields {
            return Err(DecodeError::limit(WireResourceLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn ensure_fields(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(amount);
        if observed > self.max_fields {
            return Err(DecodeError::limit(WireResourceLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        Ok(())
    }

    pub(super) fn charge_message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.charge_depth(depth)?;
        self.charge_work(bytes.saturating_mul(2))
    }

    fn charge_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.max_nesting {
            return Err(DecodeError::limit(WireResourceLimit::Nesting {
                observed: depth,
                maximum: self.max_nesting,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(WireResourceLimit::WorkBytes {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn ensure_work(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(WireResourceLimit::WorkBytes {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn charge_reference(&mut self, maximum: usize) -> Result<(), DecodeError> {
        let observed = self.references.saturating_add(1);
        if observed > maximum {
            return Err(DecodeError::limit(WireResourceLimit::References {
                observed,
                maximum,
            }));
        }
        self.references = observed;
        Ok(())
    }

    pub(super) fn ensure_references(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.references.saturating_add(amount);
        if observed > self.max_references {
            return Err(DecodeError::limit(WireResourceLimit::References {
                observed,
                maximum: self.max_references,
            }));
        }
        Ok(())
    }

    pub(super) fn ensure_depth(&self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.max_nesting {
            return Err(DecodeError::limit(WireResourceLimit::Nesting {
                observed: depth,
                maximum: self.max_nesting,
            }));
        }
        Ok(())
    }

    pub(super) fn record_allocation(&mut self, amount: usize) {
        self.allocations = self.allocations.saturating_add(1);
        self.retained_bytes = amount;
    }

    pub(super) const fn decode_report(&self) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    pub(super) const fn rewrite_report(
        &self,
        input_bytes: usize,
        output_bytes: usize,
        changed: bool,
    ) -> RewriteReport {
        RewriteReport {
            input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
            changed,
        }
    }
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) input_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) references: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_references: usize,
    pub(super) max_depth: u32,
    max_nesting: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}
