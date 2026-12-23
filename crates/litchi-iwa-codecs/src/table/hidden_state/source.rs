use super::{
    DecodeError, FieldSpan, STATE_UID_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD, UuidSnapshot,
    field_bytes, field_varint, read_varint,
};

pub(super) fn for_each_field_for_emit(
    source: &[u8],
    mut callback: impl FnMut(FieldSpan) -> Result<(), DecodeError>,
) -> Result<(), DecodeError> {
    let mut offset = 0;
    while offset < source.len() {
        let field = parse_field_for_emit(source, &mut offset)?;
        callback(field)?;
    }
    Ok(())
}

pub(super) fn parse_field_for_emit(
    source: &[u8],
    offset: &mut usize,
) -> Result<FieldSpan, DecodeError> {
    let start = *offset;
    let key = read_varint(source, offset)?;
    if !key.canonical {
        return Err(DecodeError::noncanonical("protobuf field key"));
    }
    let raw = u32::try_from(key.value).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
    let number = raw >> 3;
    let wire = u8::try_from(raw & 7).map_err(|_| buffa::DecodeError::InvalidWireType(raw & 7))?;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER || wire == 4 {
        return Err(buffa::DecodeError::InvalidFieldNumber.into());
    }
    // Keep the payload span separate from the length varint.  The source
    // bytes are later fed to nested strict walkers, so including the length
    // prefix here would make a valid nested message look malformed.
    let mut value_start = *offset;
    let (value_end, value_canonical, length_canonical) = match wire {
        0 => {
            let value = read_varint(source, offset)?;
            (*offset, value.canonical, true)
        },
        1 => {
            let end = offset.checked_add(8).ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, true)
        },
        2 => {
            let len = read_varint(source, offset)?;
            let n = usize::try_from(len.value).map_err(|_| buffa::DecodeError::MessageTooLarge)?;
            value_start = *offset;
            let end = offset.checked_add(n).ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, len.canonical)
        },
        3 => {
            let end = skip_group_for_emit(source, offset, number)?;
            (end, true, true)
        },
        5 => {
            let end = offset.checked_add(4).ok_or_else(DecodeError::projection)?;
            if end > source.len() {
                return Err(buffa::DecodeError::UnexpectedEof.into());
            }
            *offset = end;
            (end, true, true)
        },
        _ => return Err(buffa::DecodeError::InvalidWireType(raw & 7).into()),
    };
    Ok(FieldSpan {
        number,
        wire,
        start,
        end: *offset,
        value_start,
        value_end,
        value_canonical,
        length_canonical,
    })
}

fn skip_group_for_emit(
    source: &[u8],
    offset: &mut usize,
    opening: u32,
) -> Result<usize, DecodeError> {
    loop {
        let key = read_varint(source, offset)?;
        if !key.canonical {
            return Err(DecodeError::noncanonical("protobuf group field key"));
        }
        let raw = u32::try_from(key.value).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
        let number = raw >> 3;
        let wire = raw & 7;
        if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
            return Err(buffa::DecodeError::InvalidFieldNumber.into());
        }
        match wire {
            4 if number == opening => return Ok(*offset),
            4 => return Err(buffa::DecodeError::InvalidEndGroup(number).into()),
            3 => {
                skip_group_for_emit(source, offset, number)?;
            },
            0 => {
                let _ = read_varint(source, offset)?;
            },
            1 => {
                let end = offset.checked_add(8).ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            2 => {
                let len = read_varint(source, offset)?;
                if !len.canonical {
                    return Err(DecodeError::noncanonical("protobuf group length"));
                }
                let n =
                    usize::try_from(len.value).map_err(|_| buffa::DecodeError::MessageTooLarge)?;
                let end = offset.checked_add(n).ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            5 => {
                let end = offset.checked_add(4).ok_or_else(DecodeError::projection)?;
                if end > source.len() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                *offset = end;
            },
            _ => return Err(buffa::DecodeError::InvalidWireType(wire).into()),
        }
    }
}

pub(super) fn source_field_payload(source: &[u8], field: FieldSpan) -> Result<&[u8], DecodeError> {
    field_bytes(source, field)
}

pub(super) fn state_uid_from_payload(source: &[u8]) -> Result<Option<UuidSnapshot>, DecodeError> {
    let mut offset = 0;
    let mut uid = None;
    while offset < source.len() {
        let field = parse_field_for_emit(source, &mut offset)?;
        if field.number == STATE_UID_FIELD {
            let bytes = field_bytes(source, field)?;
            let mut inner = 0;
            let mut lower = None;
            let mut upper = None;
            while inner < bytes.len() {
                let child = parse_field_for_emit(bytes, &mut inner)?;
                match child.number {
                    UUID_LOWER_FIELD => lower = Some(field_varint(bytes, child)?),
                    UUID_UPPER_FIELD => upper = Some(field_varint(bytes, child)?),
                    _ => {},
                }
            }
            if let (Some(lower), Some(upper)) = (lower, upper) {
                uid = Some(UuidSnapshot::new(lower, upper));
            }
        }
    }
    Ok(uid)
}
