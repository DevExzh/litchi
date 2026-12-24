use super::{DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_RECURSION};

#[derive(Debug, Clone, Copy)]
pub(super) struct RawField<'source> {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) raw: &'source [u8],
    pub(super) payload: Option<&'source [u8]>,
    pub(super) value: Option<u64>,
    pub(super) canonical_value: bool,
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) input_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_nesting: u32,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) const fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_nesting: options.max_nesting,
            max_depth: 0,
        }
    }

    fn charge_field(&mut self) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(1);
        if observed > self.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::WorkBytes {
                observed: usize::MAX,
                maximum: self.max_work_bytes,
            })
        })?;
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn charge_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.max_nesting {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.max_nesting,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) const fn report(&self, entries: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            entries,
            retained_bytes: self.input_bytes,
            scratch_bytes: 0,
        }
    }
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    // Sibling Buffa codecs apply their own hard message ceiling during the
    // candidate checks.  This orchestration layer only owns its configured
    // finite source/output ceilings and therefore does not depend on Buffa's
    // generated/runtime constants.
    let maximum = usize::MAX;
    if options.max_input_bytes > maximum {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: options.max_input_bytes,
            maximum,
        }));
    }
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: source.len(),
            maximum: options.max_input_bytes,
        }));
    }
    if options.max_nesting == 0 || options.max_nesting > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.max_nesting,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

pub(super) fn parse_field<'source>(
    source: &mut &'source [u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<RawField<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    let original = *source;
    let (tag, canonical_key) = take_varint(source)?;
    if !canonical_key {
        return Err(DecodeError::invalid("protobuf field key is not canonical"));
    }
    budget.charge_field()?;
    let raw_tag = u32::try_from(tag).map_err(|_| DecodeError::wire("field number overflow"))?;
    let number = raw_tag >> 3;
    if number == 0 || number > 0x1fff_ffff {
        return Err(DecodeError::wire("invalid protobuf field number"));
    }
    let wire = u8::try_from(raw_tag & 7).map_err(|_| DecodeError::wire("wire type overflow"))?;
    let (payload, value, canonical_value) = match wire {
        0 => {
            let (value, canonical) = take_varint(source)?;
            (None, Some(value), canonical)
        },
        1 => {
            take_exact(source, 8)?;
            (None, None, true)
        },
        2 => {
            let (length, canonical) = take_varint(source)?;
            if !canonical {
                return Err(DecodeError::invalid(
                    "length-delimited size is not canonical",
                ));
            }
            let length = usize::try_from(length)
                .map_err(|_| DecodeError::wire("length-delimited size overflow"))?;
            (Some(take_exact(source, length)?), None, true)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Nesting {
                    observed: u32::MAX,
                    maximum: budget.max_nesting,
                })
            })?;
            budget.charge_depth(child_depth)?;
            skip_group(source, number, child_depth, budget)?;
            (None, None, true)
        },
        4 => return Err(DecodeError::wire("unexpected protobuf end-group")),
        5 => {
            take_exact(source, 4)?;
            (None, None, true)
        },
        _ => return Err(DecodeError::wire("invalid protobuf wire type")),
    };
    let consumed = original.len().saturating_sub(source.len());
    let raw = &original[..consumed];
    budget.charge_work(consumed)?;
    Ok(Some(RawField {
        number,
        wire,
        raw,
        payload,
        value,
        canonical_value,
    }))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    loop {
        if source.is_empty() {
            return Err(DecodeError::wire("unterminated protobuf group"));
        }
        let original = *source;
        let (tag, canonical_key) = take_varint(source)?;
        if !canonical_key {
            return Err(DecodeError::invalid("protobuf group key is not canonical"));
        }
        budget.charge_field()?;
        let raw_tag = u32::try_from(tag).map_err(|_| DecodeError::wire("group field overflow"))?;
        let number = raw_tag >> 3;
        let wire =
            u8::try_from(raw_tag & 7).map_err(|_| DecodeError::wire("group wire overflow"))?;
        match wire {
            0 => {
                let _ = take_varint(source)?;
            },
            1 => {
                take_exact(source, 8)?;
            },
            2 => {
                let (length, canonical) = take_varint(source)?;
                if !canonical {
                    return Err(DecodeError::invalid("group length is not canonical"));
                }
                let length = usize::try_from(length)
                    .map_err(|_| DecodeError::wire("group length overflow"))?;
                take_exact(source, length)?;
            },
            3 => {
                let child_depth = depth.checked_add(1).ok_or_else(|| {
                    DecodeError::limit(DecodeLimit::Nesting {
                        observed: u32::MAX,
                        maximum: budget.max_nesting,
                    })
                })?;
                budget.charge_depth(child_depth)?;
                skip_group(source, number, child_depth, budget)?;
            },
            4 if number == expected => {
                let consumed = original.len().saturating_sub(source.len());
                budget.charge_work(consumed)?;
                return Ok(());
            },
            4 => return Err(DecodeError::wire("mismatched protobuf end-group")),
            5 => {
                take_exact(source, 4)?;
            },
            _ => return Err(DecodeError::wire("invalid group wire type")),
        }
        let consumed = original.len().saturating_sub(source.len());
        budget.charge_work(consumed)?;
    }
}

fn take_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original
            .get(index)
            .ok_or_else(|| DecodeError::wire("truncated protobuf varint"))?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::wire("protobuf varint is too long"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            *source = &original[consumed..];
            return Ok((value, canonical_varint_len(value) == consumed));
        }
    }
    Err(DecodeError::wire("protobuf varint is too long"))
}

fn take_exact<'source>(
    source: &mut &'source [u8],
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    if source.len() < length {
        return Err(DecodeError::wire("truncated protobuf field"));
    }
    let (selected, remaining) = source.split_at(length);
    *source = remaining;
    Ok(selected)
}

pub(super) fn canonical_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_| DecodeError::allocation(amount))?;
    if output.capacity() != amount {
        return Err(DecodeError::allocation(amount));
    }
    Ok(output)
}
