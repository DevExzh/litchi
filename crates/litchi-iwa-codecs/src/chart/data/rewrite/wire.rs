use super::RewriteError;

#[derive(Debug, Clone, Copy)]
pub(super) struct RawField<'source> {
    pub(super) source: &'source [u8],
    pub(super) start: usize,
    pub(super) tag_end: usize,
    pub(super) value_start: usize,
    payload_start: usize,
    payload_end: usize,
    pub(super) end: usize,
    pub(super) number: u32,
    pub(super) wire_type: u32,
    pub(super) nested_fields: usize,
}

impl<'source> RawField<'source> {
    pub(super) fn len(self) -> usize {
        self.end - self.start
    }

    pub(super) fn tag_len(self) -> usize {
        self.tag_end - self.start
    }

    pub(super) fn value_len(self) -> usize {
        self.payload_end.saturating_sub(self.payload_start)
    }

    pub(super) fn payload(self) -> Result<&'source [u8], RewriteError> {
        if self.wire_type != 2 {
            return Err(RewriteError::projection());
        }
        Ok(&self.source[self.payload_start..self.payload_end])
    }

    pub(super) fn fixed64_bytes(self, source: &[u8]) -> Result<[u8; 8], RewriteError> {
        if self.wire_type != 1 || self.value_len() != 8 {
            return Err(RewriteError::projection());
        }
        source[self.value_start..self.end]
            .try_into()
            .map_err(|_| RewriteError::projection())
    }
}

pub(super) fn next_raw_field<'source>(
    source: &'source [u8],
    cursor: &mut usize,
) -> Result<Option<RawField<'source>>, RewriteError> {
    if *cursor == source.len() {
        return Ok(None);
    }
    if *cursor > source.len() {
        return Err(RewriteError::projection());
    }
    let start = *cursor;
    let (tag, tag_end) = read_varint(source, *cursor)?;
    *cursor = tag_end;
    let number = u32::try_from(tag >> 3).map_err(|_| RewriteError::projection())?;
    let wire_type = u32::try_from(tag & 7).map_err(|_| RewriteError::projection())?;
    if number == 0 || wire_type == 4 || wire_type == 6 || wire_type == 7 {
        return Err(RewriteError::projection());
    }
    let value_start = *cursor;
    let (payload_start, payload_end, end) = match wire_type {
        0 => {
            let (_, end) = read_varint(source, *cursor)?;
            (value_start, end, end)
        },
        1 => {
            let end = checked_end(source, *cursor, 8)?;
            (value_start, end, end)
        },
        2 => {
            let (length, payload_start) = read_varint(source, *cursor)?;
            let length = usize::try_from(length).map_err(|_| RewriteError::projection())?;
            let payload_end = checked_end(source, payload_start, length)?;
            (payload_start, payload_end, payload_end)
        },
        3 => {
            let (end, nested_fields) = skip_group(source, *cursor, number)?;
            *cursor = end;
            return Ok(Some(RawField {
                source,
                start,
                tag_end,
                value_start,
                payload_start: value_start,
                payload_end: end,
                end,
                number,
                wire_type,
                nested_fields,
            }));
        },
        5 => {
            let end = checked_end(source, *cursor, 4)?;
            (value_start, end, end)
        },
        _ => return Err(RewriteError::projection()),
    };
    *cursor = end;
    Ok(Some(RawField {
        source,
        start,
        tag_end,
        value_start,
        payload_start,
        payload_end,
        end,
        number,
        wire_type,
        nested_fields: 0,
    }))
}

fn read_varint(source: &[u8], start: usize) -> Result<(u64, usize), RewriteError> {
    let mut value = 0u64;
    for index in 0..10usize {
        let position = start.checked_add(index).ok_or(RewriteError::projection())?;
        let byte = *source.get(position).ok_or(RewriteError::projection())?;
        if index == 9 && byte > 1 {
            return Err(RewriteError::projection());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            if index > 0 && value < (1u64 << (index * 7)) {
                return Err(RewriteError::projection());
            }
            return Ok((value, position + 1));
        }
    }
    Err(RewriteError::projection())
}

fn checked_end(source: &[u8], start: usize, length: usize) -> Result<usize, RewriteError> {
    let end = start
        .checked_add(length)
        .ok_or(RewriteError::projection())?;
    if end > source.len() {
        return Err(RewriteError::projection());
    }
    Ok(end)
}

fn skip_group(
    source: &[u8],
    mut cursor: usize,
    expected: u32,
) -> Result<(usize, usize), RewriteError> {
    let mut nested_fields = 0usize;
    while cursor < source.len() {
        let (tag, tag_end) = read_varint(source, cursor)?;
        cursor = tag_end;
        let number = u32::try_from(tag >> 3).map_err(|_| RewriteError::projection())?;
        let wire_type = u32::try_from(tag & 7).map_err(|_| RewriteError::projection())?;
        nested_fields = nested_fields
            .checked_add(1)
            .ok_or(RewriteError::projection())?;
        match wire_type {
            0 => cursor = read_varint(source, cursor)?.1,
            1 => cursor = checked_end(source, cursor, 8)?,
            2 => {
                let (length, payload) = read_varint(source, cursor)?;
                let length = usize::try_from(length).map_err(|_| RewriteError::projection())?;
                cursor = checked_end(source, payload, length)?;
            },
            3 => {
                let (end, child_fields) = skip_group(source, cursor, number)?;
                cursor = end;
                nested_fields = nested_fields
                    .checked_add(child_fields)
                    .ok_or(RewriteError::projection())?;
            },
            4 if number == expected => return Ok((cursor, nested_fields)),
            4 => return Err(RewriteError::projection()),
            5 => cursor = checked_end(source, cursor, 4)?,
            _ => return Err(RewriteError::projection()),
        }
    }
    Err(RewriteError::projection())
}
