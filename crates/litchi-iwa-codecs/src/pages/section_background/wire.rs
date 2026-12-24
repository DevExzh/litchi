use super::{DecodeOptions, DecodeReport, Error, LimitKind, MAX_FIELD_NUMBER, RewriteReport};

#[derive(Clone, Copy)]
pub(super) struct Field<'a> {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) value: Value<'a>,
    pub(super) raw: &'a [u8],
}

#[derive(Clone, Copy)]
pub(super) enum Value<'a> {
    Varint(u64, usize),
    Fixed64,
    Bytes(&'a [u8]),
    Group,
    Fixed32(u32),
}
enum ParseItem<'a> {
    Field(Field<'a>),
    EndGroup(u32),
}

impl<'a> Field<'a> {
    pub(super) fn bytes(self) -> Result<&'a [u8], Error> {
        match self.value {
            Value::Bytes(value) if self.wire == 2 => Ok(value),
            _ => Err(Error::invalid()),
        }
    }
    pub(super) fn canonical_varint(self) -> Result<u64, Error> {
        match self.value {
            Value::Varint(value, encoded)
                if self.wire == 0 && encoded_varint_len(value) == encoded =>
            {
                Ok(value)
            },
            _ => Err(Error::invalid()),
        }
    }
    pub(super) fn float(self) -> Result<f32, Error> {
        match self.value {
            Value::Fixed32(bits) if self.wire == 5 => Ok(f32::from_bits(bits)),
            _ => Err(Error::invalid()),
        }
    }
}

pub(super) fn next_field<'a>(
    source: &mut &'a [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'a>>, Error> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(Error::invalid()),
        None => Ok(None),
    }
}

fn parse_field<'a>(
    source: &mut &'a [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'a>>, Error> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.depth(depth)?;
    budget.field()?;
    let original = *source;
    let tag = take_canonical_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_| Error::invalid())?;
    let wire = u8::try_from(tag & 7).map_err(|_| Error::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(Error::invalid());
    }
    let value = match wire {
        0 => {
            let (value, encoded) = take_varint_relaxed(source)?;
            Value::Varint(value, encoded)
        },
        1 => {
            let _ = take(source, 8)?;
            Value::Fixed64
        },
        2 => {
            let length =
                usize::try_from(take_canonical_varint(source)?).map_err(|_| Error::invalid())?;
            Value::Bytes(take(source, length)?)
        },
        3 => {
            let child = depth.checked_add(1).ok_or_else(Error::invalid)?;
            skip_group(source, number, budget, child)?;
            Value::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            let bytes = take(source, 4)?;
            Value::Fixed32(u32::from_le_bytes(bytes.try_into().expect("four bytes")))
        },
        _ => return Err(Error::invalid()),
    };
    let consumed = original.len() - source.len();
    budget.charge_work(consumed)?;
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
) -> Result<(), Error> {
    loop {
        match parse_field(source, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(_)) | None => return Err(Error::invalid()),
        }
    }
}

fn take<'a>(source: &mut &'a [u8], amount: usize) -> Result<&'a [u8], Error> {
    if source.len() < amount {
        return Err(Error::invalid());
    }
    let (selected, rest) = source.split_at(amount);
    *source = rest;
    Ok(selected)
}

fn take_canonical_varint(source: &mut &[u8]) -> Result<u64, Error> {
    let (value, consumed) = take_varint_relaxed(source)?;
    if encoded_varint_len(value) != consumed {
        return Err(Error::invalid());
    }
    Ok(value)
}

fn take_varint_relaxed(source: &mut &[u8]) -> Result<(u64, usize), Error> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or_else(Error::invalid)?;
        if index == 9 && byte > 1 {
            return Err(Error::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, consumed));
        }
    }
    Err(Error::invalid())
}

pub(super) const fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) input_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
}

impl Budget {
    pub(super) fn new(input_bytes: usize, options: DecodeOptions) -> Result<Self, Error> {
        if input_bytes > options.max_input_bytes {
            return Err(Error::limited(LimitKind::InputBytes {
                observed: input_bytes,
                maximum: options.max_input_bytes,
            }));
        }
        Ok(Self {
            options,
            input_bytes,
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            allocations: 0,
        })
    }
    pub(super) fn preauthorize_nested(&mut self, bytes: usize, depth: u32) -> Result<(), Error> {
        self.depth(depth)?;
        self.charge_work(bytes)
    }
    pub(super) fn depth(&mut self, observed: u32) -> Result<(), Error> {
        self.max_depth = self.max_depth.max(observed);
        if observed > self.options.recursion_limit {
            return Err(Error::limited(LimitKind::Nesting {
                observed,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }
    pub(super) fn field(&mut self) -> Result<(), Error> {
        self.fields = self.fields.checked_add(1).ok_or_else(Error::invalid)?;
        if self.fields > self.options.max_fields {
            return Err(Error::limited(LimitKind::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        Ok(())
    }
    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), Error> {
        self.work_bytes = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(Error::invalid)?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(Error::limited(LimitKind::WorkBytes {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }
    pub(super) const fn decode_report(&self) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
        }
    }
    pub(super) const fn rewrite_report(&self, output_bytes: usize, changed: bool) -> RewriteReport {
        RewriteReport {
            input_bytes: self.input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            changed,
            allocations: self.allocations,
        }
    }
}
