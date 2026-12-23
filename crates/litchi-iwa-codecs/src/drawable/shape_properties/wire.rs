use super::{
    BUFFA_LOGICAL_ALLOCATIONS_PER_TRAVERSAL, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    DrawableSnapshot, GeometrySnapshot, MAX_MESSAGE_BYTES, MAX_RECURSION, size_of, varint_len,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedField {
    pub(super) number: u32,
    wire: u8,
    key_canonical: bool,
    pub(super) start: usize,
    value_start: usize,
    value_end: usize,
    pub(super) end: usize,
    varint: Option<u64>,
    varint_canonical: Option<bool>,
    length_canonical: Option<bool>,
}

#[derive(Debug)]
pub(super) struct NestedFixed {
    pub(super) fields: Vec<ParsedField>,
    pub(super) first: f32,
    pub(super) second: f32,
}

#[derive(Debug)]
pub(super) struct GeometryScan {
    pub(super) fields: Vec<ParsedField>,
    pub(super) position: Option<NestedFixed>,
    pub(super) size: Option<NestedFixed>,
    pub(super) snapshot: GeometrySnapshot,
}

#[derive(Debug)]
pub(super) struct Scan<'source> {
    pub(super) fields: Vec<ParsedField>,
    pub(super) geometry_field: Option<ParsedField>,
    pub(super) geometry: Option<GeometryScan>,
    pub(super) snapshot: DrawableSnapshot<'source>,
    pub(super) accounting: Accounting,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Accounting {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    scratch_bytes: usize,
}

impl Budget {
    pub(super) const fn new() -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            allocations: 0,
            scratch_bytes: 0,
        }
    }

    fn message(&mut self, source_bytes: usize, options: DecodeOptions) -> Result<(), DecodeError> {
        self.work(source_bytes, options)?;
        Ok(())
    }

    fn field(&mut self, span: usize, options: DecodeOptions) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
        if self.fields > options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: options.max_fields,
            }));
        }
        self.work(span, options)
    }

    fn work(&mut self, amount: usize, options: DecodeOptions) -> Result<(), DecodeError> {
        self.work_bytes = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: options.max_work_bytes,
            }));
        }
        Ok(())
    }

    fn reserve_fields(
        &mut self,
        capacity: usize,
        options: DecodeOptions,
    ) -> Result<Vec<ParsedField>, DecodeError> {
        let scratch = capacity
            .checked_mul(size_of::<ParsedField>())
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Scratch {
                    observed: usize::MAX,
                    maximum: options.max_scratch_bytes,
                })
            })?;
        self.scratch_bytes = self.scratch_bytes.checked_add(scratch).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
        if self.scratch_bytes > options.max_scratch_bytes {
            return Err(DecodeError::limit(DecodeLimit::Scratch {
                observed: self.scratch_bytes,
                maximum: options.max_scratch_bytes,
            }));
        }
        self.allocations = self.allocations.checked_add(1).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
        if self.allocations > options.max_allocations {
            return Err(DecodeError::limit(DecodeLimit::Allocations {
                observed: self.allocations,
                maximum: options.max_allocations,
            }));
        }
        let mut fields = Vec::new();
        fields
            .try_reserve_exact(capacity)
            .map_err(|_| DecodeError::allocation("parsed field list"))?;
        Ok(fields)
    }

    pub(super) fn buffa_traversal(
        &mut self,
        fields: usize,
        work_bytes: usize,
        scratch_fields: usize,
        options: DecodeOptions,
    ) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(fields).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
        if self.fields > options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: options.max_fields,
            }));
        }
        self.work_bytes = self.work_bytes.checked_add(work_bytes).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: options.max_work_bytes,
            }));
        }
        let scratch = scratch_fields
            .checked_mul(size_of::<ParsedField>())
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Scratch {
                    observed: usize::MAX,
                    maximum: options.max_scratch_bytes,
                })
            })?;
        self.scratch_bytes = self.scratch_bytes.checked_add(scratch).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
        if self.scratch_bytes > options.max_scratch_bytes {
            return Err(DecodeError::limit(DecodeLimit::Scratch {
                observed: self.scratch_bytes,
                maximum: options.max_scratch_bytes,
            }));
        }
        self.allocations = self
            .allocations
            .checked_add(BUFFA_LOGICAL_ALLOCATIONS_PER_TRAVERSAL)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Allocations {
                    observed: usize::MAX,
                    maximum: options.max_allocations,
                })
            })?;
        if self.allocations > options.max_allocations {
            return Err(DecodeError::limit(DecodeLimit::Allocations {
                observed: self.allocations,
                maximum: options.max_allocations,
            }));
        }
        Ok(())
    }

    fn depth(&mut self, depth: u32, options: DecodeOptions) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > options.recursion_limit {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: options.recursion_limit,
            }));
        }
        Ok(())
    }

    pub(super) const fn accounting(self) -> Accounting {
        Accounting {
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            scratch_bytes: self.scratch_bytes,
        }
    }
}

impl<'source> Scan<'source> {
    pub(super) fn report(&self, source_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: source_bytes,
            fields: self.accounting.fields,
            work_bytes: self.accounting.work_bytes,
            max_depth: self.accounting.max_depth,
            allocations: self.accounting.allocations,
            retained_bytes: source_bytes,
            scratch_bytes: self.accounting.scratch_bytes,
        }
    }
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let maximum = options.max_input_bytes.min(MAX_MESSAGE_BYTES);
    if source.len() > maximum || options.max_input_bytes > MAX_MESSAGE_BYTES {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: source.len().max(options.max_input_bytes),
            maximum,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

pub(super) fn unique_known(
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<ParsedField, DecodeError> {
    let mut found = None;
    for field in fields
        .iter()
        .copied()
        .filter(|field| field.number == number)
    {
        if found.is_some() {
            return Err(DecodeError::plain(name));
        }
        found = Some(field);
    }
    found.ok_or_else(|| DecodeError::plain(name))
}

pub(super) fn optional_known(
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<Option<ParsedField>, DecodeError> {
    let mut found = None;
    for field in fields
        .iter()
        .copied()
        .filter(|field| field.number == number)
    {
        if found.is_some() {
            return Err(DecodeError::plain(name));
        }
        found = Some(field);
    }
    Ok(found)
}

pub(super) fn require_wire(
    field: ParsedField,
    expected: u8,
    name: &'static str,
) -> Result<(), DecodeError> {
    if !field.key_canonical {
        return Err(DecodeError::plain(
            "protobuf known field key is not canonical",
        ));
    }
    if field.wire != expected {
        return Err(DecodeError::plain(name));
    }
    Ok(())
}

pub(super) fn payload(source: &[u8], field: ParsedField) -> Result<&[u8], DecodeError> {
    if field.length_canonical != Some(true) {
        return Err(DecodeError::plain("protobuf known length is not canonical"));
    }
    source
        .get(field.value_start..field.value_end)
        .ok_or_else(|| DecodeError::plain("protobuf field payload is outside source"))
}

pub(super) fn fixed32(
    source: &[u8],
    field: ParsedField,
    name: &'static str,
) -> Result<f32, DecodeError> {
    let bytes = source
        .get(field.value_start..field.value_end)
        .ok_or_else(|| DecodeError::plain(name))?;
    let bytes: [u8; 4] = bytes.try_into().map_err(|_| DecodeError::plain(name))?;
    Ok(f32::from_le_bytes(bytes))
}

pub(super) fn canonical_u32(field: ParsedField, name: &'static str) -> Result<u32, DecodeError> {
    if field.varint_canonical != Some(true) {
        return Err(DecodeError::plain(name));
    }
    let value = field.varint.ok_or_else(|| DecodeError::plain(name))?;
    if value > u64::from(u32::MAX) {
        return Err(DecodeError::plain(name));
    }
    Ok(value as u32)
}

pub(super) fn canonical_bool(field: ParsedField) -> Result<bool, DecodeError> {
    if field.varint_canonical != Some(true) {
        return Err(DecodeError::plain("protobuf boolean is not canonical"));
    }
    match field.varint {
        Some(0) => Ok(false),
        Some(1) => Ok(true),
        _ => Err(DecodeError::plain("protobuf boolean is not canonical")),
    }
}

pub(super) fn parse_message(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<ParsedField>, DecodeError> {
    let capacity = source.len().min(options.max_fields);
    let mut fields = budget.reserve_fields(capacity, options)?;
    stream_message(source, options, budget, depth, |field| {
        fields.push(field);
        Ok(())
    })?;
    Ok(fields)
}

/// Strictly scan one message's fields in wire order without retaining them.
///
/// Every field is framed, bounds-checked and charged to `budget` exactly as
/// [`parse_message`] does; `visit` sees each top-level field once.
pub(super) fn stream_message<F>(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    mut visit: F,
) -> Result<(), DecodeError>
where
    F: FnMut(ParsedField) -> Result<(), DecodeError>,
{
    budget.depth(depth, options)?;
    budget.message(source.len(), options)?;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let start = cursor;
        let (key, key_end, key_canonical) = read_varint(source, cursor)?;
        cursor = key_end;
        let number_value = key >> 3;
        let wire = (key & 7) as u8;
        if number_value == 0 || number_value > u64::from(0x1fff_ffff_u32) {
            return Err(DecodeError::plain("protobuf field number is invalid"));
        }
        let number = number_value as u32;
        if wire == 4 {
            return Err(DecodeError::plain("unexpected protobuf end-group"));
        }
        let (value_start, value_end, varint, varint_canonical, length_canonical) = match wire {
            0 => {
                let value_start = cursor;
                let (value, value_end, canonical) = read_varint(source, cursor)?;
                (value_start, value_end, Some(value), Some(canonical), None)
            },
            1 => {
                let value_end = cursor
                    .checked_add(8)
                    .ok_or_else(|| DecodeError::plain("protobuf fixed64 field length overflow"))?;
                if value_end > source.len() {
                    return Err(DecodeError::plain("truncated protobuf fixed64 field"));
                }
                (cursor, value_end, None, None, None)
            },
            2 => {
                let (length, payload_start, canonical) = read_length(source, cursor)?;
                let length = usize::try_from(length)
                    .map_err(|_| DecodeError::plain("protobuf length does not fit usize"))?;
                let value_end = payload_start.checked_add(length).ok_or_else(|| {
                    DecodeError::plain("protobuf length-delimited field overflow")
                })?;
                if value_end > source.len() {
                    return Err(DecodeError::plain(
                        "truncated protobuf length-delimited field",
                    ));
                }
                (payload_start, value_end, None, None, Some(canonical))
            },
            3 => {
                let mut group_cursor = cursor;
                skip_group(
                    source,
                    &mut group_cursor,
                    options,
                    budget,
                    depth + 1,
                    number,
                )?;
                (cursor, group_cursor, None, None, None)
            },
            5 => {
                let value_end = cursor
                    .checked_add(4)
                    .ok_or_else(|| DecodeError::plain("protobuf fixed32 field length overflow"))?;
                if value_end > source.len() {
                    return Err(DecodeError::plain("truncated protobuf fixed32 field"));
                }
                (cursor, value_end, None, None, None)
            },
            _ => return Err(DecodeError::plain("protobuf wire type is invalid")),
        };
        cursor = value_end;
        budget.field(cursor.saturating_sub(start), options)?;
        visit(ParsedField {
            number,
            wire,
            key_canonical,
            start,
            value_start,
            value_end,
            end: cursor,
            varint,
            varint_canonical,
            length_canonical,
        })?;
    }
    Ok(())
}

fn skip_group(
    source: &[u8],
    cursor: &mut usize,
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    opener: u32,
) -> Result<(), DecodeError> {
    budget.depth(depth, options)?;
    loop {
        if *cursor >= source.len() {
            return Err(DecodeError::plain("unterminated protobuf group"));
        }
        let start = *cursor;
        let (key, key_end, _) = read_varint(source, *cursor)?;
        *cursor = key_end;
        let number_value = key >> 3;
        let wire = (key & 7) as u8;
        if number_value == 0 || number_value > u64::from(0x1fff_ffff_u32) {
            return Err(DecodeError::plain("protobuf group field number is invalid"));
        }
        let number = number_value as u32;
        match wire {
            0 => {
                let (_, end, _) = read_varint(source, *cursor)?;
                *cursor = end;
            },
            1 => {
                *cursor = cursor
                    .checked_add(8)
                    .ok_or_else(|| DecodeError::plain("protobuf group fixed64 length overflow"))?;
            },
            2 => {
                let (length, payload_start, _) = read_length(source, *cursor)?;
                let length = usize::try_from(length)
                    .map_err(|_| DecodeError::plain("protobuf group length does not fit usize"))?;
                *cursor = payload_start
                    .checked_add(length)
                    .ok_or_else(|| DecodeError::plain("protobuf group length overflow"))?;
            },
            3 => {
                skip_group(source, cursor, options, budget, depth + 1, number)?;
            },
            4 => {
                if number != opener {
                    return Err(DecodeError::plain("mismatched protobuf group"));
                }
                budget.field(cursor.saturating_sub(start), options)?;
                return Ok(());
            },
            5 => {
                *cursor = cursor
                    .checked_add(4)
                    .ok_or_else(|| DecodeError::plain("protobuf group fixed32 length overflow"))?;
            },
            _ => return Err(DecodeError::plain("protobuf group wire type is invalid")),
        }
        if *cursor > source.len() {
            return Err(DecodeError::plain("truncated protobuf group"));
        }
        budget.field(cursor.saturating_sub(start), options)?;
    }
}

#[inline]
fn read_varint(source: &[u8], start: usize) -> Result<(u64, usize, bool), DecodeError> {
    // One-byte varints (most keys, lengths and flags) are always canonical.
    if let Some(&byte) = source.get(start)
        && byte < 0x80
    {
        return Ok((u64::from(byte), start + 1, true));
    }
    let mut value = 0u64;
    let mut shift = 0u32;
    let mut cursor = start;
    while cursor < source.len() && shift < 64 {
        let byte = source[cursor];
        cursor += 1;
        if shift == 63 && byte > 1 {
            return Err(DecodeError::plain("protobuf varint overflows u64"));
        }
        value |= u64::from(byte & 0x7f) << shift;
        if byte & 0x80 == 0 {
            return Ok((value, cursor, cursor - start == varint_len(value)));
        }
        shift += 7;
    }
    Err(DecodeError::plain("truncated or overlong protobuf varint"))
}

fn read_length(source: &[u8], start: usize) -> Result<(u64, usize, bool), DecodeError> {
    read_varint(source, start)
}
