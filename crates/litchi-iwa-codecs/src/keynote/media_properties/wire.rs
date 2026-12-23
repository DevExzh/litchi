use super::{
    Budget, DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
    DRAWABLE_HYPERLINK_FIELD, DRAWABLE_LOCKED_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    MOVIE_SUPER_FIELD, ParsedField, size_of,
};

pub(super) fn parse_message(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<ParsedField>, DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: depth,
            maximum: options.recursion_limit,
        }));
    }
    budget.max_depth = budget.max_depth.max(depth);
    let capacity = source.len().min(options.max_fields);
    let scratch = capacity
        .checked_mul(size_of::<ParsedField>())
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Scratch {
                observed: usize::MAX,
                maximum: options.max_scratch_bytes,
            })
        })?;
    budget.scratch_bytes = budget.scratch_bytes.checked_add(scratch).ok_or_else(|| {
        DecodeError::limit(DecodeLimit::Scratch {
            observed: usize::MAX,
            maximum: options.max_scratch_bytes,
        })
    })?;
    if budget.scratch_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::Scratch {
            observed: budget.scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    if capacity != 0 {
        budget.allocations = budget.allocations.checked_add(1).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Allocations {
                observed: usize::MAX,
                maximum: options.max_allocations,
            })
        })?;
        if budget.allocations > options.max_allocations {
            return Err(DecodeError::limit(DecodeLimit::Allocations {
                observed: budget.allocations,
                maximum: options.max_allocations,
            }));
        }
    }
    let mut fields = Vec::new();
    fields
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(scratch))?;
    let mut offset = 0;
    while offset < source.len() {
        let (field, next) =
            parse_field(source, offset, source.len(), options, budget, depth, true)?;
        fields.push(field);
        offset = next;
    }
    Ok(fields)
}

fn parse_field(
    source: &[u8],
    offset: usize,
    end: usize,
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
    owned_path: bool,
) -> Result<(ParsedField, usize), DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: depth,
            maximum: options.recursion_limit,
        }));
    }
    budget.max_depth = budget.max_depth.max(depth);
    let (key, key_end) = read_varint(source, offset, end)?;
    let number_value = key >> 3;
    let wire = (key & 7) as u8;
    if number_value == 0 || number_value > 0x1fff_ffff {
        return Err(DecodeError::plain("invalid protobuf field number"));
    }
    let number = number_value as u32;
    if owned_path
        && is_known_at_depth(number, depth)
        && key_end - offset != varint_len(u64::from(number << 3 | u32::from(wire)))
    {
        return Err(DecodeError::noncanonical("known field key"));
    }
    let (value_start, value_end, next) = match wire {
        0 => {
            let (_, value_end) = read_varint(source, key_end, end)?;
            (key_end, value_end, value_end)
        },
        1 => {
            let value_end = key_end
                .checked_add(8)
                .ok_or_else(|| DecodeError::plain("fixed64 overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated fixed64"));
            }
            (key_end, value_end, value_end)
        },
        2 => {
            let (length, payload_start) = read_varint(source, key_end, end)?;
            if owned_path
                && is_known_at_depth(number, depth)
                && payload_start - key_end != varint_len(length)
            {
                return Err(DecodeError::noncanonical("known length"));
            }
            let length =
                usize::try_from(length).map_err(|_| DecodeError::plain("length overflow"))?;
            let value_end = payload_start
                .checked_add(length)
                .ok_or_else(|| DecodeError::plain("length overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated length-delimited field"));
            }
            (payload_start, value_end, value_end)
        },
        3 => {
            if depth >= options.recursion_limit {
                return Err(DecodeError::limit(DecodeLimit::Nesting {
                    observed: depth + 1,
                    maximum: options.recursion_limit,
                }));
            }
            budget.max_depth = budget.max_depth.max(depth + 1);
            let mut cursor = key_end;
            loop {
                if cursor >= end {
                    return Err(DecodeError::plain("unterminated protobuf group"));
                }
                let (child_key, child_key_end) = read_varint(source, cursor, end)?;
                let child_wire = (child_key & 7) as u8;
                let child_number_value = child_key >> 3;
                if child_number_value == 0 || child_number_value > 0x1fff_ffff {
                    return Err(DecodeError::plain("invalid protobuf group field number"));
                }
                let child_number = child_number_value as u32;
                if child_wire == 4 {
                    if child_number != number {
                        return Err(DecodeError::plain("mismatched protobuf group"));
                    }
                    budget.visit(1, child_key_end - cursor, options)?;
                    cursor = child_key_end;
                    break;
                }
                let (_, child_next) =
                    parse_field(source, cursor, end, options, budget, depth + 1, false)?;
                cursor = child_next;
            }
            (key_end, cursor, cursor)
        },
        4 => return Err(DecodeError::plain("unexpected protobuf end group")),
        5 => {
            let value_end = key_end
                .checked_add(4)
                .ok_or_else(|| DecodeError::plain("fixed32 overflow"))?;
            if value_end > end {
                return Err(DecodeError::plain("truncated fixed32"));
            }
            (key_end, value_end, value_end)
        },
        _ => return Err(DecodeError::plain("invalid protobuf wire type")),
    };
    budget.visit(1, next - offset, options)?;
    let value = if wire == 0 {
        Some(read_varint(source, value_start, value_end)?.0)
    } else {
        None
    };
    Ok((
        ParsedField {
            number,
            wire,
            start: offset,
            key_end,
            value_start,
            value_end,
            end: next,
            value,
        },
        next,
    ))
}

fn is_known_at_depth(number: u32, depth: u32) -> bool {
    match depth {
        1 => number == MOVIE_SUPER_FIELD,
        2 => matches!(
            number,
            DRAWABLE_HYPERLINK_FIELD
                | DRAWABLE_LOCKED_FIELD
                | DRAWABLE_ASPECT_RATIO_LOCKED_FIELD
                | DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD
        ),
        _ => false,
    }
}

pub(super) fn read_varint(
    source: &[u8],
    mut offset: usize,
    end: usize,
) -> Result<(u64, usize), DecodeError> {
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
