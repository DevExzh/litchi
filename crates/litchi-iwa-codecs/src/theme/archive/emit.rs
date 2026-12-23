use super::{
    DecodeError, FieldPatch, Preflight, THEME_SUPER_FIELD, ThemeArchiveWrite,
    ThemeReferenceSnapshot, all_patches, emit_reference_list_payload,
    measure_reference_list_payload, next_field, patch_field, patch_for,
};

pub(super) fn emit_wrapper(
    source: &[u8],
    preflight: Preflight<'_>,
    write: ThemeArchiveWrite<'_>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let inner_bytes = measure_inner_without_budget(preflight.theme, write)?;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if field.number == THEME_SUPER_FIELD {
            push_varint((u64::from(THEME_SUPER_FIELD) << 3) | 2, output);
            push_varint(inner_bytes as u64, output);
            emit_inner(preflight.theme, write, output)?;
        } else {
            output.extend_from_slice(&source[field.span.start..field.span.end]);
        }
    }
    Ok(())
}

fn emit_inner(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut emitted = [false; 8];
    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if let Some((index, patch)) = patch_for(write, field.number) {
            match patch {
                FieldPatch::Preserve => {
                    output.extend_from_slice(&theme[field.span.start..field.span.end]);
                },
                FieldPatch::Clear => {},
                FieldPatch::Replace(payload) => {
                    if !emitted[index] {
                        append_raw_field(output, field.number, payload);
                        emitted[index] = true;
                    }
                },
                FieldPatch::ReferenceList {
                    field_number,
                    references,
                    ..
                } => {
                    if !emitted[index] {
                        let source = &theme[field.span.payload_start..field.span.payload_end];
                        let payload_bytes =
                            measure_reference_list_payload(source, field_number, references, None)?;
                        if payload_bytes != 0 {
                            push_varint((u64::from(field.number) << 3) | 2, output);
                            push_varint(payload_bytes as u64, output);
                            emit_reference_list_payload(source, field_number, references, output)?;
                        }
                        emitted[index] = true;
                    }
                },
            }
        } else {
            output.extend_from_slice(&theme[field.span.start..field.span.end]);
        }
    }
    for (index, patch) in all_patches(write).iter().copied().enumerate() {
        if !emitted[index] {
            match patch {
                FieldPatch::Replace(payload) => {
                    append_raw_field(output, patch_field(index), payload);
                },
                FieldPatch::ReferenceList {
                    field_number,
                    references,
                    ..
                } => {
                    let payload_bytes =
                        measure_reference_list_payload(&[], field_number, references, None)?;
                    if payload_bytes != 0 {
                        push_varint((u64::from(patch_field(index)) << 3) | 2, output);
                        push_varint(payload_bytes as u64, output);
                        emit_reference_list_payload(&[], field_number, references, output)?;
                    }
                },
                FieldPatch::Preserve | FieldPatch::Clear => {},
            }
        }
    }
    Ok(())
}

fn measure_inner_without_budget(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut output_bytes = 0usize;
    let mut emitted = [false; 8];
    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if let Some((index, patch)) = patch_for(write, field.number) {
            match patch {
                FieldPatch::Preserve => {
                    output_bytes = output_bytes
                        .checked_add(field.span.end - field.span.start)
                        .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
                },
                FieldPatch::Clear => {},
                FieldPatch::Replace(payload) if !emitted[index] => {
                    output_bytes = output_bytes
                        .checked_add(encoded_field_len(field.number, payload.len()))
                        .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
                    emitted[index] = true;
                },
                FieldPatch::Replace(_) => {},
                FieldPatch::ReferenceList {
                    field_number,
                    references,
                    ..
                } if !emitted[index] => {
                    let source = &theme[field.span.payload_start..field.span.payload_end];
                    let payload_bytes =
                        measure_reference_list_payload(source, field_number, references, None)?;
                    if payload_bytes != 0 {
                        output_bytes = output_bytes
                            .checked_add(encoded_field_len(field.number, payload_bytes))
                            .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
                    }
                    emitted[index] = true;
                },
                FieldPatch::ReferenceList { .. } => {},
            }
        } else {
            output_bytes = output_bytes
                .checked_add(field.span.end - field.span.start)
                .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
        }
    }
    for (index, patch) in all_patches(write).iter().copied().enumerate() {
        if !emitted[index] {
            match patch {
                FieldPatch::Replace(payload) => {
                    output_bytes = output_bytes
                        .checked_add(encoded_field_len(patch_field(index), payload.len()))
                        .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
                },
                FieldPatch::ReferenceList {
                    field_number,
                    references,
                    ..
                } => {
                    let payload_bytes =
                        measure_reference_list_payload(&[], field_number, references, None)?;
                    if payload_bytes != 0 {
                        output_bytes = output_bytes
                            .checked_add(encoded_field_len(patch_field(index), payload_bytes))
                            .ok_or_else(|| DecodeError::invalid("theme output length overflow"))?;
                    }
                },
                FieldPatch::Preserve | FieldPatch::Clear => {},
            }
        }
    }
    Ok(output_bytes)
}

pub(super) fn append_raw_field(output: &mut Vec<u8>, field_number: u32, payload: &[u8]) {
    push_varint((u64::from(field_number) << 3) | 2, output);
    push_varint(payload.len() as u64, output);
    output.extend_from_slice(payload);
}

pub(super) fn append_varint_field(output: &mut Vec<u8>, field_number: u32, value: u64) {
    push_varint(u64::from(field_number) << 3, output);
    push_varint(value, output);
}

pub(super) fn append_reference_field(
    output: &mut Vec<u8>,
    field_number: u32,
    reference: ThemeReferenceSnapshot,
) {
    let payload_len = reference_payload_len(reference);
    push_varint((u64::from(field_number) << 3) | 2, output);
    push_varint(payload_len as u64, output);
    append_varint_field(output, 1, reference.identifier);
    if let Some(value) = reference.deprecated_type {
        append_varint_field(output, 2, value as i64 as u64);
    }
    if let Some(value) = reference.deprecated_is_external {
        append_varint_field(output, 3, u64::from(value));
    }
}

pub(super) fn encoded_reference_field_len(
    field_number: u32,
    reference: ThemeReferenceSnapshot,
) -> usize {
    encoded_field_len(field_number, reference_payload_len(reference))
}

fn reference_payload_len(reference: ThemeReferenceSnapshot) -> usize {
    let mut length = encoded_varint_field_len(1, reference.identifier);
    if let Some(value) = reference.deprecated_type {
        length += encoded_varint_field_len(2, value as i64 as u64);
    }
    if let Some(value) = reference.deprecated_is_external {
        length += encoded_varint_field_len(3, u64::from(value));
    }
    length
}

pub(super) fn encoded_varint_field_len(field_number: u32, value: u64) -> usize {
    varint_len(u64::from(field_number) << 3) + varint_len(value)
}

pub(super) fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

pub(super) fn encoded_field_len(field_number: u32, payload_len: usize) -> usize {
    varint_len((u64::from(field_number) << 3) | 2) + varint_len(payload_len as u64) + payload_len
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
