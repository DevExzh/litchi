use super::{
    DecodeError, DecodeLimit, DecodeOptions, END_FIELD, LEGACY_LOOP_FIELD, MODERN_LOOP_FIELD,
    MoviePlaybackSnapshot, POSTER_FIELD, START_FIELD, SUPER_FIELD, VOLUME_FIELD, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedField {
    pub(super) number: u32,
    wire: u8,
    pub(super) start: usize,
    pub(super) value_start: usize,
    value_end: usize,
    pub(super) end: usize,
    value: Option<u64>,
    pub(super) field_count: usize,
    pub(super) work_bytes: usize,
}

fn require_wire(field: ParsedField, wire: u8, name: &'static str) -> Result<(), DecodeError> {
    (field.wire == wire)
        .then_some(())
        .ok_or_else(|| DecodeError::wrong_wire(name))
}

fn fixed32(source: &[u8], field: ParsedField, name: &'static str) -> Result<f32, DecodeError> {
    let bytes: [u8; 4] = source[field.value_start..field.value_end]
        .try_into()
        .map_err(|_| DecodeError::wrong_wire(name))?;
    let value = f32::from_le_bytes(bytes);
    if !value.is_finite() || value < 0.0 {
        return Err(DecodeError::invalid(name));
    }
    Ok(value)
}

fn varint_known(field: ParsedField, name: &'static str) -> Result<u64, DecodeError> {
    let value = field.value.ok_or_else(|| DecodeError::wrong_wire(name))?;
    let len = field.value_end.saturating_sub(field.value_start);
    if varint_len(value) != len {
        return Err(DecodeError::noncanonical(name));
    }
    Ok(value)
}

fn legacy_loop_value(field: ParsedField) -> Result<i32, DecodeError> {
    let value = varint_known(field, "loopOptionAsInteger")?;
    u32::try_from(value)
        .map(|value| i32::from_le_bytes(value.to_le_bytes()))
        .map_err(|_| DecodeError::noncanonical("legacy loop value"))
}

fn modern_loop_value(field: ParsedField) -> Result<i32, DecodeError> {
    let value = varint_known(field, "loopOption")?;
    if value <= u64::from(u32::MAX) {
        return Ok(i32::from_le_bytes((value as u32).to_le_bytes()));
    }
    if field.value_end - field.value_start != 10 || (value >> 32) != u32::MAX as u64 {
        return Err(DecodeError::noncanonical("modern loop value"));
    }
    Ok(value as i64 as i32)
}

pub(super) fn varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64 - value.leading_zeros()).div_ceil(7) as usize
    }
}

#[derive(Default)]
pub(super) struct Budget {
    fields: usize,
    work: usize,
    max_depth: u32,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct OutputMeasure {
    pub(super) bytes: usize,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) scratch_bytes: usize,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct ParseAccounting {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

pub(super) fn parsed_fields_scratch(capacity: usize) -> Result<usize, DecodeError> {
    capacity
        .checked_mul(size_of::<ParsedField>())
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))
}

pub(super) fn parse_root(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(Vec<ParsedField>, ParseAccounting), DecodeError> {
    let mut result = Vec::new();
    let capacity = source.len().min(options.max_fields);
    result.try_reserve(capacity).map_err(|_| {
        DecodeError::limit(DecodeLimit::Allocations, source.len(), options.max_fields)
    })?;
    let mut offset = 0;
    while offset < source.len() {
        let (field, next) = parse_field(source, offset, source.len(), 1, options, budget)?;
        result.push(field);
        offset = next;
    }
    Ok((
        result,
        ParseAccounting {
            fields: budget.fields,
            work_bytes: budget.work,
            max_depth: budget.max_depth,
            allocations: usize::from(capacity != 0),
            scratch_bytes: parsed_fields_scratch(capacity)?,
        },
    ))
}

pub(super) fn scan_source_parts(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MoviePlaybackSnapshot, Vec<ParsedField>, ParseAccounting), DecodeError> {
    let mut budget = Budget::default();
    let (fields, accounting) = parse_root(source, options, &mut budget)?;
    let mut snapshot = MoviePlaybackSnapshot {
        has_super: false,
        start_time: None,
        end_time: 0.0,
        poster_time: None,
        loop_mode: None,
        volume: None,
        has_legacy_loop: false,
        has_modern_loop: false,
    };
    let mut end_seen = false;
    let mut legacy = None;
    let mut modern = None;
    for field in fields.iter().copied() {
        match field.number {
            SUPER_FIELD => {
                require_wire(field, 2, "TSD.MovieArchive.super")?;
                if snapshot.has_super {
                    return Err(DecodeError::duplicate("TSD.MovieArchive.super"));
                }
                snapshot.has_super = true;
            },
            START_FIELD => {
                require_wire(field, 5, "startTime")?;
                if snapshot.start_time.is_some() {
                    return Err(DecodeError::duplicate("startTime"));
                }
                snapshot.start_time = Some(fixed32(source, field, "startTime")?);
            },
            END_FIELD => {
                require_wire(field, 5, "endTime")?;
                if end_seen {
                    return Err(DecodeError::duplicate("endTime"));
                }
                end_seen = true;
                snapshot.end_time = fixed32(source, field, "endTime")?;
            },
            POSTER_FIELD => {
                require_wire(field, 5, "posterTime")?;
                if snapshot.poster_time.is_some() {
                    return Err(DecodeError::duplicate("posterTime"));
                }
                snapshot.poster_time = Some(fixed32(source, field, "posterTime")?);
            },
            VOLUME_FIELD => {
                require_wire(field, 5, "volume")?;
                if snapshot.volume.is_some() {
                    return Err(DecodeError::duplicate("volume"));
                }
                let value = fixed32(source, field, "volume")?;
                if !(0.0..=1.0).contains(&value) {
                    return Err(DecodeError::invalid(
                        "movie volume must be finite and in 0.0..=1.0",
                    ));
                }
                snapshot.volume = Some(value);
            },
            LEGACY_LOOP_FIELD => {
                require_wire(field, 0, "loopOptionAsInteger")?;
                if legacy.is_some() {
                    return Err(DecodeError::duplicate("loopOptionAsInteger"));
                }
                legacy = Some(legacy_loop_value(field)?);
                snapshot.has_legacy_loop = true;
            },
            MODERN_LOOP_FIELD => {
                require_wire(field, 0, "loopOption")?;
                if modern.is_some() {
                    return Err(DecodeError::duplicate("loopOption"));
                }
                modern = Some(modern_loop_value(field)?);
                snapshot.has_modern_loop = true;
            },
            _ => {},
        }
    }
    if !snapshot.has_super {
        return Err(DecodeError::missing("TSD.MovieArchive.super"));
    }
    if !end_seen {
        return Err(DecodeError::missing("endTime"));
    }
    if snapshot.end_time <= 0.0 {
        return Err(DecodeError::invalid(
            "movie endTime must be finite and positive",
        ));
    }
    if let Some(start) = snapshot.start_time {
        if snapshot.end_time <= start {
            return Err(DecodeError::invalid(
                "movie endTime must be later than startTime",
            ));
        }
    }
    if let (Some(left), Some(right)) = (legacy, modern) {
        if left != right {
            return Err(DecodeError::invalid(
                "movie legacy and modern loop fields conflict",
            ));
        }
    }
    snapshot.loop_mode = modern.or(legacy);
    Ok((snapshot, fields, accounting))
}

pub(super) fn scan_source_with_accounting(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MoviePlaybackSnapshot, ParseAccounting), DecodeError> {
    let (snapshot, _fields, accounting) = scan_source_parts(source, options)?;
    Ok((snapshot, accounting))
}

fn parse_field(
    source: &[u8],
    offset: usize,
    end: usize,
    depth: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(ParsedField, usize), DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::nesting(depth, options.recursion_limit));
    }
    budget.max_depth = budget.max_depth.max(depth);
    let (key, key_end) = read_varint(source, offset, end, false)?;
    let number = (key >> 3) as u32;
    let wire = (key & 7) as u8;
    if number == 0 {
        return Err(DecodeError::wire("field number zero"));
    }
    if is_known_field(number) && key_end - offset != varint_len(key) {
        return Err(DecodeError::noncanonical("known field key"));
    }
    budget.fields = budget
        .fields
        .checked_add(1)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Fields, usize::MAX, options.max_fields))?;
    if budget.fields > options.max_fields {
        return Err(DecodeError::limit(
            DecodeLimit::Fields,
            budget.fields,
            options.max_fields,
        ));
    }
    let (value_start, value_end, next, children_count, children_work) = match wire {
        0 => {
            let (_, value_end) = read_varint(source, key_end, end, false)?;
            (key_end, value_end, value_end, 0, 0)
        },
        1 => {
            let value_end = key_end
                .checked_add(8)
                .ok_or_else(|| DecodeError::wire("fixed64 overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated fixed64"));
            }
            (key_end, value_end, value_end, 0, 0)
        },
        2 => {
            let (length, payload_start) = read_varint(source, key_end, end, false)?;
            if number == SUPER_FIELD && payload_start - key_end != varint_len(length) {
                return Err(DecodeError::noncanonical("known length framing"));
            }
            let length =
                usize::try_from(length).map_err(|_| DecodeError::wire("length overflow"))?;
            let value_end = payload_start
                .checked_add(length)
                .ok_or_else(|| DecodeError::wire("length overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated length-delimited field"));
            }
            (payload_start, value_end, value_end, 0, 0)
        },
        3 => {
            if depth >= options.recursion_limit {
                return Err(DecodeError::nesting(
                    depth.saturating_add(1),
                    options.recursion_limit,
                ));
            }
            // A group needs one more nesting level than its key, even when it
            // is empty; report it so exact replay limits admit the group.
            budget.max_depth = budget.max_depth.max(depth + 1);
            let mut cursor = key_end;
            let mut found_end = false;
            let mut count = 0usize;
            let mut child_work = 0usize;
            while cursor < end {
                let (child, next_child) = if let Ok((child_key, child_key_end)) =
                    read_varint(source, cursor, end, false)
                {
                    if (child_key & 7) as u8 == 4 {
                        let child_number = (child_key >> 3) as u32;
                        if child_number != number {
                            return Err(DecodeError::wire("mismatched end group"));
                        }
                        budget.fields = budget.fields.checked_add(1).ok_or_else(|| {
                            DecodeError::limit(DecodeLimit::Fields, usize::MAX, options.max_fields)
                        })?;
                        if budget.fields > options.max_fields {
                            return Err(DecodeError::limit(
                                DecodeLimit::Fields,
                                budget.fields,
                                options.max_fields,
                            ));
                        }
                        let end_work = child_key_end.saturating_sub(cursor);
                        budget.work = budget.work.checked_add(end_work).ok_or_else(|| {
                            DecodeError::limit(
                                DecodeLimit::Work,
                                usize::MAX,
                                options.max_work_bytes,
                            )
                        })?;
                        if budget.work > options.max_work_bytes {
                            return Err(DecodeError::limit(
                                DecodeLimit::Work,
                                budget.work,
                                options.max_work_bytes,
                            ));
                        }
                        (
                            ParsedField {
                                number: child_number,
                                wire: 4,
                                start: cursor,
                                value_start: child_key_end,
                                value_end: child_key_end,
                                end: child_key_end,
                                value: None,
                                field_count: 1,
                                work_bytes: end_work,
                            },
                            child_key_end,
                        )
                    } else {
                        parse_field(source, cursor, end, depth + 1, options, budget)?
                    }
                } else {
                    return Err(DecodeError::wire("truncated group field"));
                };
                cursor = next_child;
                count = count.saturating_add(child.field_count);
                child_work = child_work.saturating_add(child.work_bytes);
                if child.wire == 4 {
                    if child.number != number {
                        return Err(DecodeError::wire("mismatched end group"));
                    }
                    found_end = true;
                    break;
                }
            }
            if !found_end {
                return Err(DecodeError::wire("unterminated group"));
            }
            (key_end, cursor, cursor, count, child_work)
        },
        4 => return Err(DecodeError::wire("unexpected end group")),
        5 => {
            let value_end = key_end
                .checked_add(4)
                .ok_or_else(|| DecodeError::wire("fixed32 overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated fixed32"));
            }
            (key_end, value_end, value_end, 0, 0)
        },
        _ => return Err(DecodeError::wire("invalid wire type")),
    };
    let value = if wire == 0 {
        Some(read_varint(source, value_start, value_end, false)?.0)
    } else {
        None
    };
    let field_work = next.saturating_sub(offset).saturating_add(children_work);
    budget.work = budget
        .work
        .checked_add(field_work)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes))?;
    if budget.work > options.max_work_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::Work,
            budget.work,
            options.max_work_bytes,
        ));
    }
    Ok((
        ParsedField {
            number,
            wire,
            start: offset,
            value_start,
            value_end,
            end: next,
            value,
            field_count: children_count.saturating_add(1),
            work_bytes: field_work,
        },
        next,
    ))
}

const fn is_known_field(number: u32) -> bool {
    matches!(
        number,
        SUPER_FIELD
            | START_FIELD
            | END_FIELD
            | POSTER_FIELD
            | LEGACY_LOOP_FIELD
            | VOLUME_FIELD
            | MODERN_LOOP_FIELD
    )
}

fn read_varint(
    source: &[u8],
    mut offset: usize,
    end: usize,
    canonical: bool,
) -> Result<(u64, usize), DecodeError> {
    let start = offset;
    let mut value = 0u64;
    for index in 0..10 {
        if offset >= end {
            return Err(DecodeError::wire("truncated varint"));
        }
        let byte = source[offset];
        offset += 1;
        if index == 9 && byte > 1 {
            return Err(DecodeError::wire("varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            if canonical && offset - start != varint_len(value) {
                return Err(DecodeError::noncanonical("known varint"));
            }
            return Ok((value, offset));
        }
    }
    Err(DecodeError::wire("varint too long"))
}
