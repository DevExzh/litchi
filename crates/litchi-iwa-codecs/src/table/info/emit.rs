use super::{
    Budget, DRAWABLE_LOCKED_FIELD, DecodeError, DecodeOptions, StrictField, TABLE_MODEL_FIELD,
    TABLE_SUPER_FIELD, TableInfoLockWrite, next_strict_field, require_canonical_bool,
};

#[derive(Clone, Copy, Debug)]
struct FieldSpan<'source> {
    field: StrictField<'source>,
    start: usize,
    end: usize,
}

/// Visit complete strict field spans while retaining the original source.
///
/// The visitor is used only for the selected `super` envelope.  It therefore
/// never materializes unknown fields, and callers can copy their original
/// framing directly into a candidate buffer.
fn visit_field_spans<'source, F>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    mut visitor: F,
) -> Result<(), DecodeError>
where
    F: FnMut(FieldSpan<'source>) -> Result<(), DecodeError>,
{
    budget.charge_message(source.len())?;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_strict_field(&mut remaining, options, budget)?
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        let end = source.len() - remaining.len();
        visitor(FieldSpan { field, start, end })?;
    }
    Ok(())
}

#[derive(Clone, Copy, Debug)]
pub(super) struct RewriteMeasure {
    pub(super) output_bytes: usize,
    pub(super) drawable_bytes: usize,
    pub(super) model_bytes: usize,
}

pub(super) fn effective_lock_value(
    current: Option<bool>,
    write: TableInfoLockWrite,
) -> Option<bool> {
    match write.locked() {
        Some(value) if !value && write.preserves_absent_unlocked() && current.is_none() => None,
        Some(value) => Some(value),
        None => None,
    }
}

pub(super) fn adjusted_field_count(
    source_fields: usize,
    current: Option<bool>,
    target: Option<bool>,
) -> Result<usize, DecodeError> {
    match (current, target) {
        (None, Some(_)) => source_fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::field_limit(usize::MAX, usize::MAX)),
        (Some(_), None) => source_fields
            .checked_sub(1)
            .ok_or_else(DecodeError::projection),
        _ => Ok(source_fields),
    }
}

pub(super) fn measure_lock_rewrite(
    source: &[u8],
    write: TableInfoLockWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<RewriteMeasure, DecodeError> {
    let nested_options = options.descend()?;
    let mut output_bytes = 0usize;
    let mut drawable_bytes = None;
    let mut model_bytes = None;
    let mut saw_super = false;
    let mut saw_model = false;
    budget.charge_message(source.len())?;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_strict_field(&mut remaining, options, budget)?
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        let end = source.len() - remaining.len();
        match field.number {
            TABLE_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.super",
                    ));
                }
                saw_super = true;
                let payload = field.length_delimited()?;
                let nested = measure_drawable_rewrite(payload, write, nested_options, budget)?;
                drawable_bytes = Some(nested);
                let field_length = encoded_length_delimited_field_len(TABLE_SUPER_FIELD, nested)?;
                output_bytes = output_bytes
                    .checked_add(field_length)
                    .ok_or_else(DecodeError::projection)?;
            },
            TABLE_MODEL_FIELD => {
                if saw_model {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.table_model",
                    ));
                }
                saw_model = true;
                let payload = field.length_delimited()?;
                model_bytes = Some(payload.len());
                output_bytes = output_bytes
                    .checked_add(end - start)
                    .ok_or_else(DecodeError::projection)?;
            },
            _ => {
                output_bytes = output_bytes
                    .checked_add(end - start)
                    .ok_or_else(DecodeError::projection)?;
            },
        }
    }
    if !saw_super || !saw_model {
        return Err(DecodeError::projection());
    }
    Ok(RewriteMeasure {
        output_bytes,
        drawable_bytes: drawable_bytes.ok_or_else(DecodeError::projection)?,
        model_bytes: model_bytes.ok_or_else(DecodeError::projection)?,
    })
}

fn measure_drawable_rewrite(
    source: &[u8],
    write: TableInfoLockWrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut output_bytes = 0usize;
    let mut current = None;
    visit_field_spans(source, options, budget, |span| {
        if span.field.number == DRAWABLE_LOCKED_FIELD {
            if current.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "TSD.DrawableArchive.locked",
                ));
            }
            current = Some(require_canonical_bool(span.field.varint()?)?);
        } else {
            output_bytes = output_bytes
                .checked_add(span.end - span.start)
                .ok_or_else(DecodeError::projection)?;
        }
        Ok(())
    })?;
    if let Some(value) = effective_lock_value(current, write) {
        output_bytes = output_bytes
            .checked_add(encoded_varint_field_len(
                DRAWABLE_LOCKED_FIELD,
                u64::from(value),
            ))
            .ok_or_else(DecodeError::projection)?;
    }
    Ok(output_bytes)
}

pub(super) fn emit_lock_rewrite(
    source: &[u8],
    write: TableInfoLockWrite,
    options: DecodeOptions,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let nested_options = options.descend()?;
    let mut saw_super = false;
    let mut saw_model = false;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_strict_field_without_budget(&mut remaining, options)?;
        let end = source.len() - remaining.len();
        match field.number {
            TABLE_SUPER_FIELD => {
                if saw_super {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.super",
                    ));
                }
                saw_super = true;
                let payload = field.length_delimited()?;
                let nested_len = measure_drawable_unbudgeted(payload, write, nested_options)?;
                append_length_delimited_field(output, TABLE_SUPER_FIELD, nested_len)?;
                emit_drawable_rewrite(payload, write, nested_options, output)?;
            },
            TABLE_MODEL_FIELD => {
                if saw_model {
                    return Err(DecodeError::duplicate_singular(
                        "TST.TableInfoArchive.table_model",
                    ));
                }
                saw_model = true;
                append_rewrite_bytes(output, &source[start..end])?;
            },
            _ => append_rewrite_bytes(output, &source[start..end])?,
        }
    }
    if !saw_super || !saw_model {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn measure_drawable_unbudgeted(
    source: &[u8],
    write: TableInfoLockWrite,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let mut output_bytes = 0usize;
    let mut current = None;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_strict_field_without_budget(&mut remaining, options)?;
        let end = source.len() - remaining.len();
        if field.number == DRAWABLE_LOCKED_FIELD {
            if current.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "TSD.DrawableArchive.locked",
                ));
            }
            current = Some(require_canonical_bool(field.varint()?)?);
        } else {
            output_bytes = output_bytes
                .checked_add(end - start)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    if let Some(value) = effective_lock_value(current, write) {
        output_bytes = output_bytes
            .checked_add(encoded_varint_field_len(
                DRAWABLE_LOCKED_FIELD,
                u64::from(value),
            ))
            .ok_or_else(DecodeError::projection)?;
    }
    Ok(output_bytes)
}

fn emit_drawable_rewrite(
    source: &[u8],
    write: TableInfoLockWrite,
    options: DecodeOptions,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut current = None;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_strict_field_without_budget(&mut remaining, options)?;
        let end = source.len() - remaining.len();
        if field.number == DRAWABLE_LOCKED_FIELD {
            if current.is_some() {
                return Err(DecodeError::duplicate_singular(
                    "TSD.DrawableArchive.locked",
                ));
            }
            current = Some(require_canonical_bool(field.varint()?)?);
        } else {
            append_rewrite_bytes(output, &source[start..end])?;
        }
    }
    if let Some(value) = effective_lock_value(current, write) {
        append_varint_field(output, DRAWABLE_LOCKED_FIELD, u64::from(value))?;
    }
    Ok(())
}

fn next_strict_field_without_budget<'source>(
    source: &mut &'source [u8],
    options: DecodeOptions,
) -> Result<StrictField<'source>, DecodeError> {
    let mut budget = Budget::new(DecodeOptions::new(
        source.len().max(1),
        usize::MAX,
        usize::MAX,
        options.recursion_limit,
    ));
    next_strict_field(source, options, &mut budget)?
        .ok_or_else(|| buffa::DecodeError::UnexpectedEof.into())
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn encoded_varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn encoded_length_delimited_field_len(
    number: u32,
    payload_len: usize,
) -> Result<usize, DecodeError> {
    let payload_len = u64::try_from(payload_len).map_err(|_error| DecodeError::projection())?;
    varint_len(u64::from(number) << 3)
        .checked_add(varint_len(payload_len))
        .and_then(|length| length.checked_add(payload_len as usize))
        .ok_or_else(DecodeError::projection)
}

pub(super) fn reserve_rewrite_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_error| DecodeError::allocation(amount))?;
    Ok(output)
}

pub(super) fn append_rewrite_bytes(output: &mut Vec<u8>, bytes: &[u8]) -> Result<(), DecodeError> {
    let remaining = output
        .capacity()
        .checked_sub(output.len())
        .ok_or_else(DecodeError::projection)?;
    if bytes.len() > remaining {
        return Err(DecodeError::projection());
    }
    output.extend_from_slice(bytes);
    Ok(())
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) -> Result<(), DecodeError> {
    let required = encoded_varint_field_len(number, value);
    let remaining = output
        .capacity()
        .checked_sub(output.len())
        .ok_or_else(DecodeError::projection)?;
    if required > remaining {
        return Err(DecodeError::projection());
    }
    push_varint(u64::from(number) << 3, output);
    push_varint(value, output);
    Ok(())
}

fn append_length_delimited_field(
    output: &mut Vec<u8>,
    number: u32,
    payload_len: usize,
) -> Result<(), DecodeError> {
    let required = encoded_length_delimited_field_len(number, payload_len)?;
    let remaining = output
        .capacity()
        .checked_sub(output.len())
        .ok_or_else(DecodeError::projection)?;
    if required - payload_len > remaining {
        return Err(DecodeError::projection());
    }
    push_varint((u64::from(number) << 3) | 2, output);
    push_varint(
        u64::try_from(payload_len).map_err(|_error| DecodeError::projection())?,
        output,
    );
    Ok(())
}

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
