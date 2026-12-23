use super::{
    DRAWABLES_FIELD, DecodeError, MIN_SIGN_EXTENDED_INT32, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, ReferenceSnapshot,
    canonical_varint_len,
};

#[derive(Clone, Copy, Debug)]
pub(super) enum UnmeteredValue<'source> {
    Varint(u64),
    Fixed64,
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Clone, Copy, Debug)]
pub(super) struct UnmeteredField<'source> {
    pub(super) number: u32,
    pub(super) value: UnmeteredValue<'source>,
}

pub(super) fn parse_unmetered_field<'source>(
    source: &mut &'source [u8],
) -> Result<Option<UnmeteredField<'source>>, ()> {
    if source.is_empty() {
        return Ok(None);
    }
    let (tag, _) = read_varint_unmetered(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_| ())?;
    if number == 0 {
        return Err(());
    }
    let wire = (tag & 7) as u8;
    let value = match wire {
        0 => UnmeteredValue::Varint(read_varint_unmetered(source)?.0),
        1 => {
            take_exact_unmetered(source, 8)?;
            UnmeteredValue::Fixed64
        },
        2 => {
            let length = usize::try_from(read_varint_unmetered(source)?.0).map_err(|_| ())?;
            UnmeteredValue::LengthDelimited(take_exact_unmetered(source, length)?)
        },
        3 => {
            skip_group_unmetered(source, number)?;
            UnmeteredValue::Group
        },
        4 => return Err(()),
        5 => {
            take_exact_unmetered(source, 4)?;
            UnmeteredValue::Fixed32
        },
        _ => return Err(()),
    };
    Ok(Some(UnmeteredField { number, value }))
}

pub(super) fn find_reference_field(source: &[u8], target: u64) -> Result<&[u8], DecodeError> {
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = parse_unmetered_field(&mut remaining).map_err(|_| DecodeError::projection())?;
        let end = source.len() - remaining.len();
        let field = field.ok_or_else(DecodeError::projection)?;
        if field.number != DRAWABLES_FIELD {
            continue;
        }
        let UnmeteredValue::LengthDelimited(payload) = field.value else {
            return Err(DecodeError::projection());
        };
        let reference =
            parse_unmetered_reference(payload).map_err(|_| DecodeError::projection())?;
        if reference.identifier == target {
            return Ok(&source[start..end]);
        }
    }
    Err(DecodeError::invalid_permutation())
}

pub(super) fn parse_unmetered_reference<'source>(
    source: &'source [u8],
) -> Result<ReferenceSnapshot<'source>, ()> {
    let mut remaining = source;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while let Some(field) = parse_unmetered_field(&mut remaining)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                let UnmeteredValue::Varint(value) = field.value else {
                    return Err(());
                };
                if identifier.replace(value).is_some() {
                    return Err(());
                }
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                let UnmeteredValue::Varint(value) = field.value else {
                    return Err(());
                };
                let value = decode_int32_unmetered(value)?;
                if deprecated_type.replace(value).is_some() {
                    return Err(());
                }
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                let UnmeteredValue::Varint(value) = field.value else {
                    return Err(());
                };
                if deprecated_is_external.replace(value != 0).is_some() {
                    return Err(());
                }
            },
            _ => {},
        }
    }
    let identifier = identifier.ok_or(())?;
    if identifier == 0 {
        return Err(());
    }
    Ok(ReferenceSnapshot {
        raw: source,
        identifier,
        deprecated_type,
        deprecated_is_external,
    })
}

fn read_varint_unmetered(source: &mut &[u8]) -> Result<(u64, bool), ()> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or(())?;
        if index == 9 && byte > 1 {
            return Err(());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, canonical_varint_len(value) == consumed));
        }
    }
    Err(())
}

fn decode_int32_unmetered(value: u64) -> Result<i32, ()> {
    if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
        return Err(());
    }
    Ok(value as i32)
}

fn take_exact_unmetered<'source>(
    source: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], ()> {
    if source.len() < length {
        return Err(());
    }
    let (selected, remaining) = source.split_at(length);
    *source = remaining;
    Ok(selected)
}

fn skip_group_unmetered(source: &mut &[u8], expected: u32) -> Result<(), ()> {
    loop {
        if source.is_empty() {
            return Err(());
        }
        let (tag, _) = read_varint_unmetered(source)?;
        let number = u32::try_from(tag >> 3).map_err(|_| ())?;
        match (tag & 7) as u8 {
            0 => {
                let _ = read_varint_unmetered(source)?;
            },
            1 => {
                take_exact_unmetered(source, 8)?;
            },
            2 => {
                let length = usize::try_from(read_varint_unmetered(source)?.0).map_err(|_| ())?;
                let _ = take_exact_unmetered(source, length)?;
            },
            3 => skip_group_unmetered(source, number)?,
            4 if number == expected => return Ok(()),
            4 => return Err(()),
            5 => {
                take_exact_unmetered(source, 4)?;
            },
            _ => return Err(()),
        }
    }
}
