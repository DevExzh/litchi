use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, FIELD_SPAN_RESERVE_BATCH,
    MAX_FIELD_NUMBER, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct FieldSpan {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) key_canonical: bool,
    pub(super) length_canonical: bool,
}

#[derive(Debug, Clone, Copy)]
struct Varint {
    value: u64,
    canonical: bool,
}

pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) rules: usize,
    pub(super) scratch_bytes: usize,
    pub(super) allocations: usize,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work: 0,
            max_depth: 1,
            rules: 0,
            scratch_bytes: 0,
            allocations: 0,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(1)
            .ok_or(DecodeError::projection())?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        Ok(())
    }

    pub(super) fn work(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.work = self
            .work
            .checked_add(bytes)
            .ok_or(DecodeError::projection())?;
        if self.work > self.options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: self.work,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    fn depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }

    pub(super) fn rules(&mut self) -> Result<(), DecodeError> {
        self.rules = self.rules.checked_add(1).ok_or(DecodeError::projection())?;
        if self.rules > self.options.max_rules {
            return Err(DecodeError::limit(DecodeLimit::Rules {
                observed: self.rules,
                maximum: self.options.max_rules,
            }));
        }
        Ok(())
    }

    pub(super) fn allocate(&mut self) -> Result<(), DecodeError> {
        self.allocations = self
            .allocations
            .checked_add(1)
            .ok_or(DecodeError::projection())?;
        if self.allocations > self.options.max_allocations {
            return Err(DecodeError::limit(DecodeLimit::Allocations {
                observed: self.allocations,
                maximum: self.options.max_allocations,
            }));
        }
        Ok(())
    }

    pub(super) fn scratch(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(bytes)
            .ok_or(DecodeError::projection())?;
        Ok(())
    }

    pub(super) fn duplicate_rule_work(rule_count: usize) -> Result<usize, DecodeError> {
        rule_count
            .checked_mul(rule_count.saturating_sub(1))
            .and_then(|value| value.checked_div(2))
            .ok_or(DecodeError::projection())
    }

    fn reserve_spans(&mut self, count: usize) -> Result<(), DecodeError> {
        let bytes = count
            .checked_mul(size_of::<FieldSpan>())
            .ok_or(DecodeError::projection())?;
        self.scratch(bytes)
    }

    pub(super) fn report(
        &self,
        input_bytes: usize,
        output_bytes: usize,
        allocations: usize,
        retained_bytes: usize,
    ) -> DecodeReport {
        DecodeReport {
            input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work,
            max_depth: self.max_depth,
            rules: self.rules,
            allocations,
            retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }
}

pub(super) fn scan_fields(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<FieldSpan>, DecodeError> {
    budget.depth(depth)?;
    let mut fields = Vec::new();
    let mut offset = 0usize;
    while offset < source.len() {
        if fields.len() == fields.capacity() {
            let remaining = options.max_fields.saturating_sub(fields.len());
            if remaining != 0 {
                let additional = fields
                    .capacity()
                    .clamp(1, FIELD_SPAN_RESERVE_BATCH)
                    .min(remaining);
                reserve_field_spans(&mut fields, additional, budget)?;
            }
        }
        let field = parse_field(source, &mut offset, budget, depth)?;
        // `parse_field` accounts for the aggregate field ceiling before this
        // point.  A successful parse therefore always has room in the vector;
        // keep the invariant explicit rather than allowing `push` to perform
        // an infallible growth if a future budget change violates it.
        if fields.len() == fields.capacity() {
            return Err(DecodeError::projection());
        }
        fields.push(field);
    }
    Ok(fields)
}

pub(super) fn reserve_field_spans(
    fields: &mut Vec<FieldSpan>,
    count: usize,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let scratch = count
        .checked_mul(size_of::<FieldSpan>())
        .ok_or(DecodeError::projection())?;
    // Charge both limits before asking the allocator for memory.  The
    // scratch charge is deliberately first so an arithmetic/budget failure
    // cannot leave an allocation behind.
    budget.reserve_spans(count)?;
    budget.allocate()?;
    fields
        .try_reserve_exact(count)
        .map_err(|_| DecodeError::allocation(scratch))
}

fn parse_field(
    source: &[u8],
    offset: &mut usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<FieldSpan, DecodeError> {
    let start = *offset;
    let key = read_varint(source, offset)?;
    let number = u32::try_from(key.value >> 3).map_err(|_| DecodeError::invalid("field number"))?;
    let wire = u8::try_from(key.value & 7).map_err(|_| DecodeError::invalid("wire type"))?;
    if number == 0 || number > MAX_FIELD_NUMBER || wire == 4 {
        return Err(DecodeError::invalid("field key"));
    }
    budget.field()?;
    let mut value_start = *offset;
    let (value_end, length_canonical) = match wire {
        0 => {
            let value = read_varint(source, offset)?;
            (*offset, value.canonical)
        },
        1 => {
            let end = offset
                .checked_add(8)
                .ok_or(DecodeError::invalid("fixed64"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("fixed64"));
            }
            *offset = end;
            (end, true)
        },
        2 => {
            let length = read_varint(source, offset)?;
            let length_value =
                usize::try_from(length.value).map_err(|_| DecodeError::invalid("length"))?;
            value_start = *offset;
            let end = offset
                .checked_add(length_value)
                .ok_or(DecodeError::invalid("length"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("length"));
            }
            *offset = end;
            (end, length.canonical)
        },
        3 => {
            let end = skip_group(source, offset, budget, depth, number)?;
            (end, true)
        },
        5 => {
            let end = offset
                .checked_add(4)
                .ok_or(DecodeError::invalid("fixed32"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("fixed32"));
            }
            *offset = end;
            (end, true)
        },
        _ => return Err(DecodeError::invalid("wire type")),
    };
    Ok(FieldSpan {
        number,
        wire,
        start,
        end: *offset,
        value_start,
        value_end,
        key_canonical: key.canonical,
        length_canonical,
    })
}

fn skip_group(
    source: &[u8],
    offset: &mut usize,
    budget: &mut Budget,
    depth: u32,
    opening_number: u32,
) -> Result<usize, DecodeError> {
    let next_depth = depth.checked_add(1).ok_or(DecodeError::projection())?;
    budget.depth(next_depth)?;
    loop {
        if *offset >= source.len() {
            return Err(DecodeError::invalid("unterminated unknown group"));
        }
        let key = read_varint(source, offset)?;
        let number =
            u32::try_from(key.value >> 3).map_err(|_| DecodeError::invalid("group field"))?;
        let wire = u8::try_from(key.value & 7).map_err(|_| DecodeError::invalid("group wire"))?;
        if number == 0 || number > MAX_FIELD_NUMBER {
            return Err(DecodeError::invalid("group field"));
        }
        budget.field()?;
        match wire {
            4 => {
                if number != opening_number {
                    return Err(DecodeError::invalid("mismatched unknown group"));
                }
                return Ok(*offset);
            },
            3 => {
                skip_group(source, offset, budget, next_depth, number)?;
            },
            0 => {
                let _ = read_varint(source, offset)?;
            },
            1 => {
                let end = offset
                    .checked_add(8)
                    .ok_or(DecodeError::invalid("group fixed64"))?;
                if end > source.len() {
                    return Err(DecodeError::invalid("group fixed64"));
                }
                *offset = end;
            },
            2 => {
                let length = read_varint(source, offset)?;
                let length = usize::try_from(length.value)
                    .map_err(|_| DecodeError::invalid("group length"))?;
                let end = offset
                    .checked_add(length)
                    .ok_or(DecodeError::invalid("group length"))?;
                if end > source.len() {
                    return Err(DecodeError::invalid("group length"));
                }
                *offset = end;
            },
            5 => {
                let end = offset
                    .checked_add(4)
                    .ok_or(DecodeError::invalid("group fixed32"))?;
                if end > source.len() {
                    return Err(DecodeError::invalid("group fixed32"));
                }
                *offset = end;
            },
            _ => return Err(DecodeError::invalid("group wire")),
        }
    }
}

fn read_varint(source: &[u8], offset: &mut usize) -> Result<Varint, DecodeError> {
    let start = *offset;
    let mut value = 0u64;
    for shift in (0..70).step_by(7) {
        let byte = *source
            .get(*offset)
            .ok_or(DecodeError::invalid("truncated varint"))?;
        *offset = offset.checked_add(1).ok_or(DecodeError::projection())?;
        if shift == 63 && byte > 1 {
            return Err(DecodeError::invalid("varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << shift;
        if byte & 0x80 == 0 {
            let canonical = *offset - start == varint_len(value);
            return Ok(Varint { value, canonical });
        }
    }
    Err(DecodeError::invalid("varint overflow"))
}

pub(super) fn varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 128 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn read_varint_value(source: &[u8], field: FieldSpan) -> Result<u64, DecodeError> {
    let mut offset = field.value_start;
    Ok(read_varint(source, &mut offset)?.value)
}
