use super::{DecodeError, DecodeLimit, DecodeOptions, WorkBudget, begin_scan, finish_scan, wire};

#[derive(Debug)]
pub(super) enum FieldAction {
    Keep,
    Remove,
    LengthDelimited(Vec<u8>),
    Varint(u64),
}

pub(super) fn rewrite_message<F>(
    source: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
    mut action: F,
) -> Result<Vec<u8>, DecodeError>
where
    F: FnMut(wire::Field<'_>, &[u8], &mut WorkBudget) -> Result<FieldAction, DecodeError>,
{
    let mut budget = begin_scan(source, options, work)?;
    let mut remaining = source;
    let mut output = Vec::new();
    while !remaining.is_empty() {
        let before = remaining.len();
        let field =
            wire::next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        let after = remaining.len();
        let start = source
            .len()
            .checked_sub(before)
            .ok_or_else(DecodeError::invalid)?;
        let end = source
            .len()
            .checked_sub(after)
            .ok_or_else(DecodeError::invalid)?;
        let raw = source.get(start..end).ok_or_else(DecodeError::invalid)?;
        match action(field, raw, work)? {
            FieldAction::Keep => append_bytes(&mut output, raw, options, work)?,
            FieldAction::Remove => {},
            FieldAction::LengthDelimited(payload) => {
                append_length_delimited(&mut output, field.number, &payload, options, work)?;
            },
            FieldAction::Varint(value) => {
                append_varint_field(&mut output, field.number, value, options, work)?;
            },
        }
    }
    finish_scan(work, budget, source.len())?;
    Ok(output)
}

pub(super) fn rewrite_length_delimited_path<F>(
    source: &[u8],
    path: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
    leaf: &mut F,
) -> Result<Vec<u8>, DecodeError>
where
    F: FnMut(&[u8], &mut WorkBudget) -> Result<Vec<u8>, DecodeError>,
{
    let field_number = *path.first().ok_or_else(DecodeError::invalid)?;
    let remainder = &path[1..];
    rewrite_message(source, options, work, |field, _raw, work| {
        if field.number != field_number {
            return Ok(FieldAction::Keep);
        }
        let payload = field.bytes()?;
        let rewritten = if remainder.is_empty() {
            leaf(payload, work)?
        } else {
            rewrite_length_delimited_path(payload, remainder, options, work, leaf)?
        };
        if rewritten == payload {
            Ok(FieldAction::Keep)
        } else {
            Ok(FieldAction::LengthDelimited(rewritten))
        }
    })
}

pub(super) fn patch_or_append_varint(
    source: &[u8],
    field_number: u32,
    replacement: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<Vec<u8>, DecodeError> {
    let mut present = false;
    let mut output = rewrite_message(source, options, work, |field, _raw, _work| {
        if field.number != field_number {
            return Ok(FieldAction::Keep);
        }
        let _ = field.varint()?;
        if present {
            return Err(DecodeError::invalid());
        }
        present = true;
        Ok(FieldAction::Varint(replacement))
    })?;
    if !present {
        append_varint_field(&mut output, field_number, replacement, options, work)?;
    }
    Ok(output)
}

fn field_encoded_length(field_number: u32, wire_type: u8) -> Result<usize, DecodeError> {
    let tag = (u64::from(field_number) << 3) | u64::from(wire_type);
    Ok(encoded_varint_len(tag))
}

pub(super) fn encoded_length_delimited_field_length(
    field_number: u32,
    payload_length: usize,
) -> Result<usize, DecodeError> {
    field_encoded_length(field_number, 2)?
        .checked_add(encoded_varint_len(
            u64::try_from(payload_length).map_err(|_| DecodeError::invalid())?,
        ))
        .and_then(|value| value.checked_add(payload_length))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn encoded_varint_field_length(
    field_number: u32,
    value: u64,
) -> Result<usize, DecodeError> {
    field_encoded_length(field_number, 0)?
        .checked_add(encoded_varint_len(value))
        .ok_or_else(DecodeError::invalid)
}

fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (u64::BITS as usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(super) fn append_varint(
    output: &mut Vec<u8>,
    mut value: u64,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    let length = encoded_varint_len(value);
    work.charge(length)?;
    output.try_reserve_exact(length).map_err(|_| {
        DecodeError::limited(DecodeLimit::Allocation {
            requested: output.len().saturating_add(length),
        })
    })?;
    loop {
        let mut byte = u8::try_from(value & 0x7f).map_err(|_| DecodeError::invalid())?;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return Ok(());
        }
    }
}

fn append_length_delimited(
    output: &mut Vec<u8>,
    field_number: u32,
    payload: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    let additional = encoded_length_delimited_field_length(field_number, payload.len())?;
    ensure_output_capacity(output, additional, options, work)?;
    append_varint_unchecked(output, (u64::from(field_number) << 3) | 2);
    append_varint_unchecked(
        output,
        u64::try_from(payload.len()).map_err(|_| DecodeError::invalid())?,
    );
    output.extend_from_slice(payload);
    Ok(())
}

fn append_varint_field(
    output: &mut Vec<u8>,
    field_number: u32,
    value: u64,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    let additional = encoded_varint_field_length(field_number, value)?;
    ensure_output_capacity(output, additional, options, work)?;
    append_varint_unchecked(output, u64::from(field_number) << 3);
    append_varint_unchecked(output, value);
    Ok(())
}

fn append_bytes(
    output: &mut Vec<u8>,
    bytes: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    ensure_output_capacity(output, bytes.len(), options, work)?;
    output.extend_from_slice(bytes);
    Ok(())
}

fn append_varint_unchecked(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn ensure_output_capacity(
    output: &mut Vec<u8>,
    additional: usize,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    let requested = output
        .len()
        .checked_add(additional)
        .ok_or_else(DecodeError::invalid)?;
    if requested > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: requested,
            maximum: options.max_message_bytes,
        }));
    }
    work.charge(additional)?;
    if output.capacity() < requested {
        output
            .try_reserve_exact(requested - output.len())
            .map_err(|_| DecodeError::limited(DecodeLimit::Allocation { requested }))?;
    }
    Ok(())
}

pub(super) fn copy_bytes(source: &[u8], work: &mut WorkBudget) -> Result<Vec<u8>, DecodeError> {
    work.charge(source.len())?;
    let mut output = Vec::new();
    output.try_reserve_exact(source.len()).map_err(|_| {
        DecodeError::limited(DecodeLimit::Allocation {
            requested: source.len(),
        })
    })?;
    output.extend_from_slice(source);
    Ok(output)
}
