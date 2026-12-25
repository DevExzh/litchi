use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, InvalidReason, MAX_DEPTH,
    MAX_FIELD_NUMBER, MAX_RENDER_DEPTH, str,
};

pub(super) fn require(condition: bool) -> Result<(), DecodeError> {
    if condition {
        Ok(())
    } else {
        Err(DecodeError::invalid(InvalidReason::UnexpectedField))
    }
}

pub(super) const fn present(value: bool, mask: u16) -> u16 {
    if value { mask } else { 0 }
}

pub(super) fn required<T: Copy>(value: Option<T>) -> Result<T, DecodeError> {
    value.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))
}

pub(super) fn singular(seen: &mut [bool], index: usize) -> Result<(), DecodeError> {
    let value = seen
        .get_mut(index)
        .ok_or_else(|| DecodeError::invalid(InvalidReason::UnexpectedField))?;
    if *value {
        return Err(DecodeError::invalid(InvalidReason::DuplicateField));
    }
    *value = true;
    Ok(())
}

pub(super) fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), DecodeError> {
    if slot.is_some() {
        return Err(DecodeError::invalid(InvalidReason::DuplicateField));
    }
    *slot = Some(value);
    Ok(())
}

pub(super) fn validate_unmodeled_field(
    field: Field<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    match field.number {
        9 | 11..=13 | 18 | 22..=24 | 37 | 42..=43 | 46..=47 => {
            let _value = field.varint()?;
        },
        19..=20 | 29 | 36 => {
            let _value = field.boolean()?;
        },
        7..=8 => {
            let _value = field.fixed64()?;
        },
        6 | 17 | 21 | 34..=35 => {
            let value = strict_utf8(field.bytes()?)?;
            budget.text(value.len())?;
        },
        33 | 39..=41 | 44..=45 => {
            let _value = field.bytes()?;
        },
        _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
    }
    Ok(())
}

#[derive(Clone)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    bytes: usize,
    fields: usize,
    work: usize,
    max_depth: u32,
    text: usize,
    nodes: usize,
    precedents: usize,
    ranges: usize,
    unsupported_local: usize,
    evaluator_supported: bool,
    one_time_work: usize,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        if source.len() > options.max_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_bytes,
            }));
        }
        let maximum_depth = if options.render_mode {
            MAX_RENDER_DEPTH
        } else {
            MAX_DEPTH
        };
        if options.recursion_limit == 0 || options.recursion_limit > maximum_depth {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: maximum_depth,
            }));
        }
        if options.render_mode
            && (options.render_recursion_limit == 0
                || options.render_recursion_limit > MAX_RENDER_DEPTH)
        {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.render_recursion_limit,
                maximum: MAX_RENDER_DEPTH,
            }));
        }
        Ok(Self {
            options,
            bytes: source.len(),
            fields: 0,
            work: 0,
            max_depth: 0,
            text: 0,
            nodes: 0,
            precedents: 0,
            ranges: 0,
            unsupported_local: 0,
            evaluator_supported: true,
            one_time_work: 0,
        })
    }
    pub(super) fn message(&mut self, source: &[u8], depth: u32) -> Result<(), DecodeError> {
        self.depth(depth)?;
        self.work(source.len())
    }
    fn field(&mut self) -> Result<(), DecodeError> {
        self.fields = checked(self.fields, 1)?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        Ok(())
    }
    pub(super) fn work(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.work = checked(self.work, amount)?;
        if self.work > self.options.max_work {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work,
                maximum: self.options.max_work,
            }));
        }
        Ok(())
    }
    pub(super) fn one_time_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.one_time_work = checked(self.one_time_work, amount)?;
        self.work(amount)
    }
    fn depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }
    pub(super) fn render_array_depth(&self, wire_depth: u32) -> Result<u32, DecodeError> {
        let logical_depth = wire_depth
            .checked_sub(1)
            .map(|depth| 1 + depth / 2)
            .ok_or_else(malformed)?;
        if logical_depth > self.options.render_recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: logical_depth,
                maximum: self.options.render_recursion_limit,
            }));
        }
        Ok(logical_depth)
    }
    pub(super) fn node(&mut self) -> Result<(), DecodeError> {
        self.nodes = checked(self.nodes, 1)?;
        if self.nodes > self.options.max_nodes {
            return Err(DecodeError::limited(DecodeLimit::Nodes {
                observed: self.nodes,
                maximum: self.options.max_nodes,
            }));
        }
        Ok(())
    }
    pub(super) fn precedent(&mut self) -> Result<(), DecodeError> {
        self.precedents = checked(self.precedents, 1)?;
        Ok(())
    }
    pub(super) fn range(&mut self) -> Result<(), DecodeError> {
        self.ranges = checked(self.ranges, 1)?;
        Ok(())
    }
    pub(super) fn unsupported_local(&mut self) -> Result<(), DecodeError> {
        self.unsupported_local = checked(self.unsupported_local, 1)?;
        Ok(())
    }
    pub(super) fn unsupported_evaluator(&mut self) {
        self.evaluator_supported = false;
    }
    pub(super) fn text(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.text = checked(self.text, amount)?;
        if self.text > self.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed: self.text,
                maximum: self.options.max_text_bytes,
            }));
        }
        Ok(())
    }
    pub(super) fn preflight_callback_pass(&self) -> Result<(), DecodeError> {
        let fields = self.fields.checked_mul(2);
        let pass_work = self
            .work
            .checked_sub(self.one_time_work)
            .ok_or_else(malformed)?;
        let work = pass_work
            .checked_mul(2)
            .and_then(|value| value.checked_add(self.one_time_work));
        let text = self.text.checked_mul(2);
        let probe = Self {
            options: self.options,
            bytes: self.bytes,
            fields: fields.ok_or_else(malformed)?,
            work: work.ok_or_else(malformed)?,
            max_depth: self.max_depth,
            text: text.ok_or_else(malformed)?,
            nodes: self.nodes,
            precedents: self.precedents,
            ranges: self.ranges,
            unsupported_local: self.unsupported_local,
            evaluator_supported: self.evaluator_supported,
            one_time_work: self.one_time_work,
        };
        if probe.fields > probe.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: probe.fields,
                maximum: probe.options.max_fields,
            }));
        }
        if probe.work > probe.options.max_work {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: probe.work,
                maximum: probe.options.max_work,
            }));
        }
        if probe.text > probe.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed: probe.text,
                maximum: probe.options.max_text_bytes,
            }));
        }
        Ok(())
    }
    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            bytes: self.bytes,
            fields: self.fields,
            work: self.work,
            max_depth: self.max_depth,
            text_bytes: self.text,
            node_count: self.nodes,
            precedent_count: self.precedents,
            range_count: self.ranges,
            unsupported_local_count: self.unsupported_local,
            evaluator_supported: self.evaluator_supported,
            allocations: 0,
        }
    }
}

pub(super) fn checked(left: usize, right: usize) -> Result<usize, DecodeError> {
    left.checked_add(right).ok_or_else(malformed)
}

pub(super) const fn malformed() -> DecodeError {
    DecodeError::invalid(InvalidReason::MalformedWire)
}

#[derive(Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    wire: u8,
    value: Value<'source>,
}

#[derive(Clone, Copy)]
enum Value<'source> {
    Varint { value: u64, canonical: bool },
    Fixed64(u64),
    Bytes(&'source [u8]),
    Fixed32,
}

impl Field<'_> {
    pub(super) fn varint(self) -> Result<u64, DecodeError> {
        match self.value {
            Value::Varint {
                value,
                canonical: true,
            } if self.wire == 0 => Ok(value),
            _ => Err(malformed()),
        }
    }
    pub(super) fn varint_u32(self) -> Result<u32, DecodeError> {
        u32::try_from(self.varint()?).map_err(|_error| malformed())
    }
    pub(super) fn boolean(self) -> Result<bool, DecodeError> {
        match self.varint()? {
            0 => Ok(false),
            1 => Ok(true),
            _ => Err(malformed()),
        }
    }
    pub(super) fn fixed64(self) -> Result<u64, DecodeError> {
        match self.value {
            Value::Fixed64(value) if self.wire == 1 => Ok(value),
            _ => Err(malformed()),
        }
    }
}

impl<'source> Field<'source> {
    pub(super) fn bytes(self) -> Result<&'source [u8], DecodeError> {
        match self.value {
            Value::Bytes(value) if self.wire == 2 => Ok(value),
            _ => Err(malformed()),
        }
    }
}

pub(super) fn next_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.depth(depth)?;
    budget.field()?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_error| malformed())?;
    let wire = u8::try_from(tag & 7).map_err(|_error| malformed())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(malformed());
    }
    let value = match wire {
        0 => {
            let (value, canonical) = take_varint_with_canonical(source)?;
            Value::Varint { value, canonical }
        },
        1 => {
            let raw = take(source, 8)?;
            Value::Fixed64(u64::from_le_bytes(
                raw.try_into().map_err(|_error| malformed())?,
            ))
        },
        2 => {
            let length = usize::try_from(take_varint(source)?).map_err(|_error| malformed())?;
            Value::Bytes(take(source, length)?)
        },
        5 => {
            let _raw = take(source, 4)?;
            Value::Fixed32
        },
        _ => return Err(malformed()),
    };
    Ok(Some(Field {
        number,
        wire,
        value,
    }))
}

fn take<'source>(source: &mut &'source [u8], amount: usize) -> Result<&'source [u8], DecodeError> {
    if source.len() < amount {
        return Err(malformed());
    }
    let (value, rest) = source.split_at(amount);
    *source = rest;
    Ok(value)
}

fn take_varint(source: &mut &[u8]) -> Result<u64, DecodeError> {
    let (value, canonical) = take_varint_with_canonical(source)?;
    if !canonical {
        return Err(malformed());
    }
    Ok(value)
}

fn take_varint_with_canonical(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or_else(malformed)?;
        if index == 9 && byte > 1 {
            return Err(malformed());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, varint_len(value) == consumed));
        }
    }
    Err(malformed())
}

pub(super) const fn varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(super) fn strict_utf8(source: &[u8]) -> Result<&str, DecodeError> {
    str::from_utf8(source).map_err(|_error| malformed())
}

pub(super) const fn zigzag32(value: u32) -> i32 {
    ((value >> 1) as i32) ^ (-((value & 1) as i32))
}

pub(super) const fn zigzag_encode_32(value: i32) -> u32 {
    ((value << 1) ^ (value >> 31)) as u32
}
