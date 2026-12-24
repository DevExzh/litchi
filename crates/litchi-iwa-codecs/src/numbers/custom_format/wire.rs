use super::{
    Budget, DecodeError, DecodeLimit, MAX_FIELD_NUMBER, UUID_LOWER_FIELD, UUID_UPPER_FIELD, Uuid,
    varint_len,
};

pub(super) fn scan_unknown_value(
    source: &[u8],
    cursor: usize,
    wire: u8,
    number: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut cursor = cursor;
    match wire {
        0 => {
            cursor = cursor
                .checked_add(read_varint_relaxed(source, cursor)?.1)
                .ok_or_else(DecodeError::invalid)?;
        },
        1 => cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?,
        2 => cursor = read_length_payload(source, cursor)?.1,
        3 => {
            if depth >= budget.options.recursion_limit {
                return Err(DecodeError::limited(DecodeLimit::Nesting {
                    observed: depth.saturating_add(1),
                    maximum: budget.options.recursion_limit,
                }));
            }
            let nested =
                scan_unknown_group(source, cursor, number, depth.saturating_add(1), budget)?;
            cursor = nested;
        },
        5 => cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?,
        _ => return Err(DecodeError::invalid()),
    }
    if cursor > source.len() {
        return Err(DecodeError::invalid());
    }
    Ok(cursor)
}

fn scan_unknown_group(
    source: &[u8],
    mut cursor: usize,
    group: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            if number != group {
                return Err(DecodeError::invalid());
            }
            budget.field(key_len, depth)?;
            return Ok(cursor);
        }
        let value_start = cursor;
        cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
        let bytes = if wire == 3 {
            value_start
                .checked_sub(start)
                .ok_or_else(DecodeError::invalid)?
        } else {
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?
        };
        budget.field(bytes, depth)?;
    }
    Err(DecodeError::invalid())
}

#[derive(Debug, Clone, Copy)]
pub(super) struct RawField<'source> {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) payload: Option<&'source [u8]>,
}

pub(super) fn next_raw_field<'source>(
    source: &'source [u8],
    cursor: &mut usize,
) -> Result<Option<RawField<'source>>, DecodeError> {
    if *cursor == source.len() {
        return Ok(None);
    }
    let start = *cursor;
    let (number, wire, key_len) = read_key(source, start)?;
    *cursor = cursor
        .checked_add(key_len)
        .ok_or_else(DecodeError::invalid)?;
    if wire == 4 {
        return Err(DecodeError::invalid());
    }
    let payload = match wire {
        0 => {
            *cursor = cursor
                .checked_add(read_varint_relaxed(source, *cursor)?.1)
                .ok_or_else(DecodeError::invalid)?;
            None
        },
        1 => {
            *cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?;
            None
        },
        2 => {
            let (payload, end) = read_length_payload(source, *cursor)?;
            *cursor = end;
            Some(payload)
        },
        3 => {
            *cursor = skip_group(source, *cursor, number)?;
            None
        },
        5 => {
            *cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?;
            None
        },
        _ => return Err(DecodeError::invalid()),
    };
    if *cursor > source.len() {
        return Err(DecodeError::invalid());
    }
    Ok(Some(RawField {
        number,
        wire,
        start,
        end: *cursor,
        payload,
    }))
}

fn skip_group(source: &[u8], mut cursor: usize, group: u32) -> Result<usize, DecodeError> {
    while cursor < source.len() {
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            if number != group {
                return Err(DecodeError::invalid());
            }
            return Ok(cursor);
        }
        cursor = match wire {
            0 => cursor
                .checked_add(read_varint_relaxed(source, cursor)?.1)
                .ok_or_else(DecodeError::invalid)?,
            1 => cursor.checked_add(8).ok_or_else(DecodeError::invalid)?,
            2 => read_length_payload(source, cursor)?.1,
            3 => skip_group(source, cursor, number)?,
            5 => cursor.checked_add(4).ok_or_else(DecodeError::invalid)?,
            _ => return Err(DecodeError::invalid()),
        };
        if cursor > source.len() {
            return Err(DecodeError::invalid());
        }
    }
    Err(DecodeError::invalid())
}

pub(super) fn read_key(source: &[u8], cursor: usize) -> Result<(u32, u8, usize), DecodeError> {
    let (value, length) = read_varint(source, cursor)?;
    let number = u32::try_from(value >> 3).map_err(|_| DecodeError::invalid())?;
    let wire = u8::try_from(value & 7).map_err(|_| DecodeError::invalid())?;
    // End-group (wire type 4) is parsed by the bounded group scanner; all
    // message-level callers reject it when it is not paired with a group.
    if number == 0 || number > MAX_FIELD_NUMBER || matches!(wire, 5..=7) {
        return Err(DecodeError::invalid());
    }
    Ok((number, wire, length))
}

pub(super) fn read_varint(source: &[u8], cursor: usize) -> Result<(u64, usize), DecodeError> {
    let (value, length) = read_varint_relaxed(source, cursor)?;
    if varint_len(value) != length {
        return Err(DecodeError::invalid());
    }
    Ok((value, length))
}

fn read_varint_relaxed(source: &[u8], cursor: usize) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    for offset in 0..10usize {
        let byte = *source
            .get(
                cursor
                    .checked_add(offset)
                    .ok_or_else(DecodeError::invalid)?,
            )
            .ok_or_else(DecodeError::invalid)?;
        if offset == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (offset * 7);
        if byte & 0x80 == 0 {
            return Ok((value, offset + 1));
        }
    }
    Err(DecodeError::invalid())
}

pub(super) fn read_length_payload(
    source: &[u8],
    cursor: usize,
) -> Result<(&[u8], usize), DecodeError> {
    let (length, length_bytes) = read_varint(source, cursor)?;
    let length = usize::try_from(length).map_err(|_| DecodeError::invalid())?;
    let payload_start = cursor
        .checked_add(length_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let payload_end = payload_start
        .checked_add(length)
        .ok_or_else(DecodeError::invalid)?;
    let payload = source
        .get(payload_start..payload_end)
        .ok_or_else(DecodeError::invalid)?;
    Ok((payload, payload_end))
}

pub(super) fn read_u32_advance(source: &[u8], cursor: &mut usize) -> Result<u32, DecodeError> {
    let (value, length) = read_varint(source, *cursor)?;
    *cursor = cursor
        .checked_add(length)
        .ok_or_else(DecodeError::invalid)?;
    as_u32(value)
}

pub(super) fn as_u32(value: u64) -> Result<u32, DecodeError> {
    u32::try_from(value).map_err(|_| DecodeError::invalid())
}

pub(super) fn as_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid()),
    }
}

pub(super) fn decode_uuid(source: &[u8]) -> Result<Uuid, DecodeError> {
    let mut cursor = 0usize;
    let mut lower = None;
    let mut upper = None;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        match number {
            UUID_LOWER_FIELD if wire == 0 && lower.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                lower = Some(value);
            },
            UUID_UPPER_FIELD if wire == 0 && upper.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                upper = Some(value);
            },
            UUID_LOWER_FIELD | UUID_UPPER_FIELD => return Err(DecodeError::invalid()),
            _ => {
                cursor = skip_group_or_value(source, cursor, wire, number)?;
            },
        }
        if cursor <= start || cursor > source.len() {
            return Err(DecodeError::invalid());
        }
    }
    let lower = lower.ok_or_else(DecodeError::invalid)?;
    let upper = upper.ok_or_else(DecodeError::invalid)?;
    if lower == 0 || upper == 0 {
        return Err(DecodeError::invalid());
    }
    Ok(Uuid { lower, upper })
}

/// Decode a UUID and account for each nested UUID field in the caller's
/// bounded field/work budget.  The UUID itself is still returned by value;
/// its payload remains borrowed by the surrounding list snapshot.
pub(super) fn decode_uuid_with_budget(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Uuid, DecodeError> {
    let mut cursor = 0usize;
    let mut lower = None;
    let mut upper = None;
    while cursor < source.len() {
        let start = cursor;
        let (number, wire, key_len) = read_key(source, cursor)?;
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            return Err(DecodeError::invalid());
        }
        match number {
            UUID_LOWER_FIELD if wire == 0 && lower.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                lower = Some(value);
            },
            UUID_UPPER_FIELD if wire == 0 && upper.is_none() => {
                let (value, value_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
                upper = Some(value);
            },
            UUID_LOWER_FIELD | UUID_UPPER_FIELD => return Err(DecodeError::invalid()),
            _ => {
                cursor = scan_unknown_value(source, cursor, wire, number, depth, budget)?;
            },
        }
        budget.field(
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
            depth,
        )?;
    }
    let lower = lower.ok_or_else(DecodeError::invalid)?;
    let upper = upper.ok_or_else(DecodeError::invalid)?;
    if lower == 0 || upper == 0 {
        return Err(DecodeError::invalid());
    }
    Ok(Uuid { lower, upper })
}

fn skip_group_or_value(
    source: &[u8],
    cursor: usize,
    wire: u8,
    number: u32,
) -> Result<usize, DecodeError> {
    match wire {
        0 => cursor
            .checked_add(read_varint_relaxed(source, cursor)?.1)
            .ok_or_else(DecodeError::invalid),
        1 => cursor.checked_add(8).ok_or_else(DecodeError::invalid),
        2 => read_length_payload(source, cursor).map(|(_, end)| end),
        3 => skip_group(source, cursor, number),
        5 => cursor.checked_add(4).ok_or_else(DecodeError::invalid),
        _ => Err(DecodeError::invalid()),
    }
}
