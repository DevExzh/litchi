use super::{
    BOUNDARY_CHARACTER_INDEX_FIELD, BOUNDARY_OBJECT_FIELD, NonZeroU64, ParsedEntry,
    REFERENCE_IDENTIFIER_FIELD, canonical_varint_len,
};

#[derive(Debug, Clone, Copy)]
enum UnmeteredValue<'source> {
    Varint(u64),
    Fixed64,
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct UnmeteredField<'source> {
    pub(super) number: u32,
    pub(super) raw: &'source [u8],
    pub(super) payload: Option<&'source [u8]>,
    pub(super) value: UnmeteredValue<'source>,
}

pub(super) fn parse_field_unmetered<'source>(
    source: &mut &'source [u8],
) -> Result<Option<UnmeteredField<'source>>, ()> {
    if source.is_empty() {
        return Ok(None);
    }
    let original = *source;
    let (tag, _) = read_varint_unmetered(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_| ())?;
    if number == 0 || number > 0x1fff_ffff {
        return Err(());
    }
    let payload;
    let value = match (tag & 7) as u8 {
        0 => UnmeteredValue::Varint(read_varint_unmetered(source)?.0),
        1 => {
            take_exact_unmetered(source, 8)?;
            UnmeteredValue::Fixed64
        },
        2 => {
            let length = usize::try_from(read_varint_unmetered(source)?.0).map_err(|_| ())?;
            payload = take_exact_unmetered(source, length)?;
            UnmeteredValue::LengthDelimited(payload)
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
    let consumed = original.len().saturating_sub(source.len());
    let raw = &original[..consumed];
    let payload = match value {
        UnmeteredValue::LengthDelimited(payload) => Some(payload),
        _ => None,
    };
    Ok(Some(UnmeteredField {
        number,
        raw,
        payload,
        value,
    }))
}

pub(super) fn parse_entry_unmetered(source: &[u8]) -> Result<ParsedEntry, ()> {
    let mut remaining = source;
    let mut character_index = None;
    let mut reference_identifier = None;
    while let Some(field) = parse_field_unmetered(&mut remaining)? {
        match (field.number, field.value) {
            (BOUNDARY_CHARACTER_INDEX_FIELD, UnmeteredValue::Varint(value)) => {
                if character_index
                    .replace(u32::try_from(value).map_err(|_| ())?)
                    .is_some()
                {
                    return Err(());
                }
            },
            (BOUNDARY_OBJECT_FIELD, UnmeteredValue::LengthDelimited(payload)) => {
                if reference_identifier
                    .replace(parse_reference_unmetered(payload)?)
                    .is_some()
                {
                    return Err(());
                }
            },
            _ => {},
        }
    }
    Ok(ParsedEntry {
        character_index: character_index.ok_or(())?,
        reference_identifier: reference_identifier.ok_or(())?,
    })
}

fn parse_reference_unmetered(source: &[u8]) -> Result<NonZeroU64, ()> {
    let mut remaining = source;
    let mut identifier = None;
    while let Some(field) = parse_field_unmetered(&mut remaining)? {
        if field.number != REFERENCE_IDENTIFIER_FIELD {
            continue;
        }
        let UnmeteredValue::Varint(value) = field.value else {
            return Err(());
        };
        if identifier
            .replace(NonZeroU64::new(value).ok_or(())?)
            .is_some()
        {
            return Err(());
        }
    }
    identifier.ok_or(())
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
                take_exact_unmetered(source, length)?;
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
