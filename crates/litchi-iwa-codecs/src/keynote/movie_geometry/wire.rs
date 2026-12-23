use super::{
    DRAWABLE_GEOMETRY_FIELD, DecodeError, DecodeLimit, DecodeOptions, GEOMETRY_ANGLE_FIELD,
    GEOMETRY_FLAGS_FIELD, GEOMETRY_POSITION_FIELD, GEOMETRY_SIZE_FIELD, MOVIE_SUPER_FIELD,
    POINT_X_FIELD, POINT_Y_FIELD, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedField {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) start: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) end: usize,
    pub(super) value: Option<u64>,
    field_count: usize,
}

#[derive(Default)]
pub(super) struct Budget {
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

pub(super) fn parse_message(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<ParsedField>, DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: depth,
            maximum: options.recursion_limit,
        }));
    }
    budget.max_depth = budget.max_depth.max(depth);
    let capacity = source.len().min(options.max_fields);
    let scratch = capacity
        .checked_mul(size_of::<ParsedField>())
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    let scratch_bytes = budget.scratch_bytes.checked_add(scratch).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Scratch {
            observed: usize::MAX,
            maximum: options.max_scratch_bytes,
        })
    })?;
    if scratch_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limited(DecodeLimit::Scratch {
            observed: scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    let allocation = usize::from(capacity != 0);
    let allocations = budget.allocations.checked_add(allocation).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Allocations {
            observed: usize::MAX,
            maximum: options.max_allocations,
        })
    })?;
    if allocations > options.max_allocations {
        return Err(DecodeError::limited(DecodeLimit::Allocations {
            observed: allocations,
            maximum: options.max_allocations,
        }));
    }
    let mut fields = Vec::new();
    fields.try_reserve_exact(capacity).map_err(|_| {
        DecodeError::limited(DecodeLimit::Scratch {
            observed: scratch_bytes,
            maximum: options.max_scratch_bytes,
        })
    })?;
    budget.allocations = allocations;
    budget.scratch_bytes = scratch_bytes;
    let mut offset = 0;
    while offset < source.len() {
        let (field, next) = parse_field(source, offset, source.len(), depth, options, budget)?;
        fields.push(field);
        offset = next;
    }
    Ok(fields)
}

pub(super) fn parsed_fields_scratch_envelope(
    source_bytes: usize,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    source_bytes
        .min(options.max_fields)
        .checked_mul(size_of::<ParsedField>())
        .and_then(|value| value.checked_mul(5))
        .ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })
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
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: depth,
            maximum: options.recursion_limit,
        }));
    }
    let (key, key_end) = read_varint(source, offset, end)?;
    let number_value = key >> 3;
    let wire = (key & 7) as u8;
    if number_value == 0 || number_value > 0x1fff_ffff {
        return Err(DecodeError::plain("invalid protobuf field number"));
    }
    let number = number_value as u32;
    let known = is_known_at_depth(number, depth);
    if known && key_end - offset != varint_len(key) {
        return Err(DecodeError::plain("noncanonical known geometry key"));
    }
    visit_field(budget, options, 1, key_end.saturating_sub(offset))?;
    let (value_start, value_end, next, child_count) = match wire {
        0 => {
            let (_, value_end) = read_varint(source, key_end, end)?;
            (key_end, value_end, value_end, 0)
        },
        1 => {
            let value_end = key_end
                .checked_add(8)
                .ok_or_else(|| DecodeError::plain("fixed64 overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated fixed64"));
            }
            (key_end, value_end, value_end, 0)
        },
        2 => {
            let (length, payload_start) = read_varint(source, key_end, end)?;
            if known && payload_start - key_end != varint_len(length) {
                return Err(DecodeError::plain("noncanonical known length"));
            }
            let length =
                usize::try_from(length).map_err(|_| DecodeError::plain("length overflow"))?;
            let value_end = payload_start
                .checked_add(length)
                .ok_or_else(|| DecodeError::plain("length overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated length-delimited field"));
            }
            (payload_start, value_end, value_end, 0)
        },
        3 => {
            if depth >= options.recursion_limit {
                return Err(DecodeError::limited(DecodeLimit::Nesting {
                    observed: depth + 1,
                    maximum: options.recursion_limit,
                }));
            }
            // A group needs one more nesting level than its key, even when it
            // is empty; report it so exact replay limits admit the group.
            budget.max_depth = budget.max_depth.max(depth + 1);
            let mut cursor = key_end;
            let mut count = 0usize;
            loop {
                if cursor >= end {
                    return Err(DecodeError::plain("unterminated protobuf group"));
                }
                let (child_key, child_key_end) = read_varint(source, cursor, end)?;
                let child_number = (child_key >> 3) as u32;
                let child_wire = (child_key & 7) as u8;
                if child_wire == 4 {
                    if child_number != number {
                        return Err(DecodeError::plain("mismatched protobuf group"));
                    }
                    visit_field(budget, options, 1, child_key_end - cursor)?;
                    cursor = child_key_end;
                    break;
                }
                let (child, child_next) =
                    parse_field(source, cursor, end, depth + 1, options, budget)?;
                count = count.saturating_add(child.field_count);
                cursor = child_next;
            }
            (key_end, cursor, cursor, count.saturating_add(1))
        },
        4 => return Err(DecodeError::plain("unexpected protobuf end group")),
        5 => {
            let value_end = key_end
                .checked_add(4)
                .ok_or_else(|| DecodeError::plain("fixed32 overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated fixed32"));
            }
            (key_end, value_end, value_end, 0)
        },
        _ => return Err(DecodeError::plain("invalid protobuf wire type")),
    };
    let value = if wire == 0 {
        Some(read_varint(source, value_start, value_end)?.0)
    } else {
        None
    };
    let span = next.saturating_sub(offset);
    visit_field(budget, options, 0, span)?;
    Ok((
        ParsedField {
            number,
            wire,
            start: offset,
            value_start,
            value_end,
            end: next,
            value,
            field_count: child_count.saturating_add(1),
        },
        next,
    ))
}

fn visit_field(
    budget: &mut Budget,
    options: DecodeOptions,
    fields: usize,
    work: usize,
) -> Result<(), DecodeError> {
    budget.fields = budget.fields.checked_add(fields).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Fields {
            observed: usize::MAX,
            maximum: options.max_fields,
        })
    })?;
    if budget.fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: budget.fields,
            maximum: options.max_fields,
        }));
    }
    budget.work = budget.work.checked_add(work).ok_or_else(|| {
        DecodeError::limited(DecodeLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes,
        })
    })?;
    if budget.work > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: budget.work,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(())
}

fn is_known_at_depth(number: u32, depth: u32) -> bool {
    match depth {
        1 => number == MOVIE_SUPER_FIELD,
        2 => number == DRAWABLE_GEOMETRY_FIELD,
        3 => matches!(
            number,
            GEOMETRY_POSITION_FIELD
                | GEOMETRY_SIZE_FIELD
                | GEOMETRY_FLAGS_FIELD
                | GEOMETRY_ANGLE_FIELD
        ),
        4 => matches!(number, POINT_X_FIELD | POINT_Y_FIELD),
        _ => false,
    }
}

fn read_varint(source: &[u8], mut offset: usize, end: usize) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    for index in 0..10 {
        if offset >= end {
            return Err(DecodeError::plain("truncated protobuf varint"));
        }
        let byte = source[offset];
        offset += 1;
        if index == 9 && byte > 1 {
            return Err(DecodeError::plain("protobuf varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            return Ok((value, offset));
        }
    }
    Err(DecodeError::plain("protobuf varint too long"))
}

pub(super) fn varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        ((64 - value.leading_zeros()).div_ceil(7)) as usize
    }
}
