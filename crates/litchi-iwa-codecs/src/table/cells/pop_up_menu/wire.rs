use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_FIELD_NUMBER, MAX_RECURSION,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) raw: &'source [u8],
    pub(super) payload: Option<&'source [u8]>,
    varint: Option<u64>,
    pub(super) varint_canonical: bool,
    pub(super) nested_fields: usize,
    pub(super) nested_work_bytes: usize,
    pub(super) nested_max_depth: u32,
    pub(super) end: usize,
}

impl Field<'_> {
    pub(super) fn known_varint(self) -> Result<u64, DecodeError> {
        if self.wire != 0 || !self.varint_canonical {
            return Err(DecodeError::invalid());
        }
        self.varint.ok_or_else(DecodeError::invalid)
    }

    pub(super) fn fixed64(self) -> Result<u64, DecodeError> {
        if self.wire != 1 || self.raw.len() < 8 {
            return Err(DecodeError::invalid());
        }
        let start = self
            .raw
            .len()
            .checked_sub(8)
            .ok_or_else(DecodeError::invalid)?;
        let bytes = self.raw.get(start..).ok_or_else(DecodeError::invalid)?;
        let bytes: [u8; 8] = bytes.try_into().map_err(|_| DecodeError::invalid())?;
        Ok(u64::from_le_bytes(bytes))
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    pub(super) items: usize,
    text_bytes: usize,
    pub(super) unknown_fields: bool,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_message_bytes =
            usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?;
        if options.max_message_bytes > hard_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::InputBytes {
                observed: options.max_message_bytes,
                maximum: hard_message_bytes,
            }));
        }
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::InputBytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION.min(options.recursion_limit.max(1)),
            }));
        }
        Ok(Self {
            options,
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            items: 0,
            text_bytes: 0,
            unknown_fields: false,
        })
    }

    pub(super) fn field(&mut self, amount: usize, depth: u32) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: self.options.max_fields,
            })
        })?;
        self.work_bytes = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.options.max_work_bytes,
            })
        })?;
        self.max_depth = self.max_depth.max(depth);
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }

    pub(super) fn reference(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.references = self.references.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::References {
                observed: usize::MAX,
                maximum: self.options.max_references,
            })
        })?;
        self.work_bytes = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.options.max_work_bytes,
            })
        })?;
        if self.references > self.options.max_references {
            return Err(DecodeError::limited(DecodeLimit::References {
                observed: self.references,
                maximum: self.options.max_references,
            }));
        }
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn work(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.work_bytes = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.options.max_work_bytes,
            })
        })?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn item(&mut self, text: usize) -> Result<(), DecodeError> {
        self.items = self.items.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Items {
                observed: usize::MAX,
                maximum: self.options.max_items,
            })
        })?;
        self.text_bytes = self.text_bytes.checked_add(text).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Text {
                observed: usize::MAX,
                maximum: self.options.max_text_bytes,
            })
        })?;
        if self.items > self.options.max_items {
            return Err(DecodeError::limited(DecodeLimit::Items {
                observed: self.items,
                maximum: self.options.max_items,
            }));
        }
        if self.text_bytes > self.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed: self.text_bytes,
                maximum: self.options.max_text_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn text(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.text_bytes = self.text_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Text {
                observed: usize::MAX,
                maximum: self.options.max_text_bytes,
            })
        })?;
        if self.text_bytes > self.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed: self.text_bytes,
                maximum: self.options.max_text_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn mark_unknown(&mut self) {
        self.unknown_fields = true;
    }

    pub(super) fn nested_fields(
        &mut self,
        fields: usize,
        work_bytes: usize,
        max_depth: u32,
    ) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(fields).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: self.options.max_fields,
            })
        })?;
        self.work_bytes = self.work_bytes.checked_add(work_bytes).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.options.max_work_bytes,
            })
        })?;
        self.max_depth = self.max_depth.max(max_depth);
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        if max_depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: max_depth,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }

    pub(super) fn finish(self, output_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            items: self.items,
            text_bytes: self.text_bytes,
            allocations: 0,
            retained_bytes: output_bytes,
            scratch_bytes: 0,
        }
    }
}

pub(super) fn parse_one_field<'source>(
    source: &'source [u8],
    offset: usize,
    depth: u32,
) -> Result<Field<'source>, DecodeError> {
    parse_one_field_limited(source, offset, depth, MAX_RECURSION)
}

pub(super) fn parse_one_field_limited<'source>(
    source: &'source [u8],
    offset: usize,
    depth: u32,
    recursion_limit: u32,
) -> Result<Field<'source>, DecodeError> {
    let start = offset;
    let (key, key_len) = read_varint(source, offset)?;
    let number = u32::try_from(key >> 3).map_err(|_| DecodeError::invalid())?;
    let wire = u8::try_from(key & 7).map_err(|_| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let mut cursor = offset
        .checked_add(key_len)
        .ok_or_else(DecodeError::invalid)?;
    let mut payload = None;
    let mut varint = None;
    let mut varint_canonical = true;
    match wire {
        0 => {
            let (value, length, canonical) = read_varint_relaxed(source, cursor)?;
            varint = Some(value);
            varint_canonical = canonical;
            cursor = cursor
                .checked_add(length)
                .ok_or_else(DecodeError::invalid)?;
        },
        1 => {
            cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?;
            if cursor > source.len() {
                return Err(DecodeError::invalid());
            }
        },
        2 => {
            let (length, length_bytes) = read_varint(source, cursor)?;
            cursor = cursor
                .checked_add(length_bytes)
                .ok_or_else(DecodeError::invalid)?;
            let length = usize::try_from(length).map_err(|_| DecodeError::invalid())?;
            let end = cursor
                .checked_add(length)
                .ok_or_else(DecodeError::invalid)?;
            if end > source.len() {
                return Err(DecodeError::invalid());
            }
            payload = Some(&source[cursor..end]);
            cursor = end;
        },
        3 => {
            if depth >= recursion_limit {
                return Err(DecodeError::limited(DecodeLimit::Nesting {
                    observed: depth.saturating_add(1),
                    maximum: recursion_limit,
                }));
            }
            let group = skip_group(
                source,
                cursor,
                number,
                depth.saturating_add(1),
                recursion_limit,
            )?;
            cursor = group.end;
            return Ok(Field {
                number,
                wire,
                raw: &source[start..cursor],
                payload,
                varint,
                varint_canonical,
                nested_fields: group.fields,
                nested_work_bytes: group.work_bytes,
                nested_max_depth: group.max_depth,
                end: cursor,
            });
        },
        4 => return Err(DecodeError::invalid()),
        5 => {
            cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?;
            if cursor > source.len() {
                return Err(DecodeError::invalid());
            }
        },
        _ => return Err(DecodeError::invalid()),
    }
    Ok(Field {
        number,
        wire,
        raw: &source[start..cursor],
        payload,
        varint,
        varint_canonical,
        nested_fields: 0,
        nested_work_bytes: 0,
        nested_max_depth: 0,
        end: cursor,
    })
}

#[derive(Debug, Clone, Copy)]
struct GroupScan {
    end: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
}

fn skip_group(
    source: &[u8],
    mut cursor: usize,
    root_number: u32,
    depth: u32,
    recursion_limit: u32,
) -> Result<GroupScan, DecodeError> {
    let mut stack = [0u32; 64];
    let mut stack_len = 1usize;
    stack[0] = root_number;
    let mut fields = 0usize;
    let mut work_bytes = 0usize;
    let mut max_depth = depth;
    while cursor < source.len() {
        let field_start = cursor;
        let (key, key_len) = read_varint(source, cursor)?;
        let number = u32::try_from(key >> 3).map_err(|_| DecodeError::invalid())?;
        let wire = u8::try_from(key & 7).map_err(|_| DecodeError::invalid())?;
        if number == 0 || number > MAX_FIELD_NUMBER {
            return Err(DecodeError::invalid());
        }
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        match wire {
            0 => {
                let (_, length, _) = read_varint_relaxed(source, cursor)?;
                cursor = cursor
                    .checked_add(length)
                    .ok_or_else(DecodeError::invalid)?;
            },
            1 => cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?,
            2 => {
                let (length, length_bytes) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(length_bytes)
                    .ok_or_else(DecodeError::invalid)?;
                let length = usize::try_from(length).map_err(|_| DecodeError::invalid())?;
                cursor = cursor
                    .checked_add(length)
                    .ok_or_else(DecodeError::invalid)?;
            },
            3 => {
                if stack_len >= stack.len()
                    || u32::try_from(stack_len).unwrap_or(u32::MAX) >= recursion_limit
                {
                    return Err(DecodeError::limited(DecodeLimit::Nesting {
                        observed: depth.saturating_add(stack_len as u32),
                        maximum: recursion_limit,
                    }));
                }
                stack[stack_len] = number;
                stack_len += 1;
            },
            4 => {
                if stack_len == 0 || stack[stack_len - 1] != number {
                    return Err(DecodeError::invalid());
                }
                stack_len -= 1;
                if stack_len == 0 {
                    let raw_len = cursor
                        .checked_sub(field_start)
                        .ok_or_else(DecodeError::invalid)?;
                    fields = fields.checked_add(1).ok_or_else(|| {
                        DecodeError::limited(DecodeLimit::Fields {
                            observed: usize::MAX,
                            maximum: usize::MAX,
                        })
                    })?;
                    work_bytes = work_bytes.checked_add(raw_len).ok_or_else(|| {
                        DecodeError::limited(DecodeLimit::Work {
                            observed: usize::MAX,
                            maximum: usize::MAX,
                        })
                    })?;
                    return Ok(GroupScan {
                        end: cursor,
                        fields,
                        work_bytes,
                        max_depth,
                    });
                }
            },
            5 => cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?,
            _ => return Err(DecodeError::invalid()),
        }
        if cursor > source.len() {
            return Err(DecodeError::invalid());
        }
        let raw_len = cursor
            .checked_sub(field_start)
            .ok_or_else(DecodeError::invalid)?;
        fields = fields.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
        work_bytes = work_bytes.checked_add(raw_len).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: usize::MAX,
            })
        })?;
        max_depth = max_depth.max(depth.saturating_add(stack_len as u32).saturating_sub(1));
    }
    Err(DecodeError::invalid())
}

pub(super) fn read_varint(source: &[u8], offset: usize) -> Result<(u64, usize), DecodeError> {
    let (value, consumed, canonical) = read_varint_relaxed(source, offset)?;
    if !canonical {
        return Err(DecodeError::invalid());
    }
    Ok((value, consumed))
}

pub(super) fn read_varint_relaxed(
    source: &[u8],
    offset: usize,
) -> Result<(u64, usize, bool), DecodeError> {
    let mut value = 0u64;
    let mut shift = 0u32;
    let mut index = offset;
    while index < source.len() && index - offset < 10 {
        let byte = source[index];
        let part = u64::from(byte & 0x7f);
        if shift == 63 && part > 1 {
            return Err(DecodeError::invalid());
        }
        value |= part.checked_shl(shift).ok_or_else(DecodeError::invalid)?;
        index += 1;
        if byte & 0x80 == 0 {
            let consumed = index - offset;
            return Ok((value, consumed, encoded_varint_len(value) == consumed));
        }
        shift += 7;
    }
    Err(DecodeError::invalid())
}

pub(super) const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(super) fn emit_varint_field(
    output: &mut Vec<u8>,
    number: u32,
    value: u64,
) -> Result<(), DecodeError> {
    write_varint(output, u64::from(number) << 3)?;
    write_varint(output, value)
}

pub(super) fn emit_fixed64_field(
    output: &mut Vec<u8>,
    number: u32,
    value: f64,
) -> Result<(), DecodeError> {
    if !value.is_finite() {
        return Err(DecodeError::invalid());
    }
    write_varint(output, (u64::from(number) << 3) | 1)?;
    output.extend_from_slice(&value.to_le_bytes());
    Ok(())
}

pub(super) fn emit_len_field(
    output: &mut Vec<u8>,
    number: u32,
    payload: &[u8],
) -> Result<(), DecodeError> {
    emit_len_field_header(output, number, payload.len())?;
    output.extend_from_slice(payload);
    Ok(())
}

pub(super) fn emit_len_field_header(
    output: &mut Vec<u8>,
    number: u32,
    payload_len: usize,
) -> Result<(), DecodeError> {
    write_varint(output, u64::from(number) << 3 | 2)?;
    write_varint(
        output,
        u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?,
    )
}

fn write_varint(output: &mut Vec<u8>, mut value: u64) -> Result<(), DecodeError> {
    while value >= 0x80 {
        output.push(value as u8 | 0x80);
        value >>= 7;
    }
    output.push(u8::try_from(value).map_err(|_| DecodeError::invalid())?);
    Ok(())
}
