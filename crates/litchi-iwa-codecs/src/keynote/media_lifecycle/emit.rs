use super::{
    BUILD_DRAWABLE_FIELD, Budget, BuildChunkLifecycleEdit, CHUNK_BUILD_FIELD, CHUNK_BUILD_ID_FIELD,
    CHUNK_IDENTIFIER_FIELD, CHUNK_IDENTIFIER_UUID_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    IdentifierRewrite, Parser, REFERENCE_IDENTIFIER_FIELD, SLIDE_BUILD_CHUNKS_FIELD,
    SLIDE_BUILDS_FIELD, SLIDE_DRAWABLES_Z_ORDER_FIELD, SLIDE_OWNED_DRAWABLES_FIELD,
    SlideLifecycleEdit, SlideLifecycleSnapshot, UUID_LOWER_FIELD, UUID_UPPER_FIELD, UuidRewrite,
    charge_slide_lookup_work, encoded_varint_len, find_remap, parse_reference, should_remove,
    size_of,
};

pub(super) fn measure_slide(
    source: &[u8],
    snapshot: &SlideLifecycleSnapshot<'_>,
    edit: SlideLifecycleEdit<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    charge_slide_lookup_work(snapshot, edit, budget, 1)?;
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output_bytes = 0usize;
    while let Some(field) = parser.next()? {
        let list = match field.number {
            SLIDE_OWNED_DRAWABLES_FIELD => Some(edit.append_owned_drawables),
            SLIDE_DRAWABLES_Z_ORDER_FIELD => Some(edit.append_drawables_z_order),
            SLIDE_BUILDS_FIELD => Some(edit.append_builds),
            SLIDE_BUILD_CHUNKS_FIELD => Some(edit.append_build_chunks),
            _ => None,
        };
        let replacement = if list.is_some() {
            let payload = field.bytes("slide repeated reference")?;
            let reference = parse_reference(payload, options, parser.budget, 2)?;
            if should_remove(edit.remove_identifiers, reference.identifier()) {
                0
            } else if let Some(target) = find_remap(edit.remap_identifiers, reference.identifier())
            {
                length_field_size(
                    field.number,
                    measure_reference(payload, Some(target), options, parser.budget)?,
                )?
            } else {
                field.raw.len()
            }
        } else {
            field.raw.len()
        };
        output_bytes = checked_add_output(output_bytes, replacement, options)?;
    }
    for (field, values) in [
        (SLIDE_OWNED_DRAWABLES_FIELD, edit.append_owned_drawables),
        (SLIDE_DRAWABLES_Z_ORDER_FIELD, edit.append_drawables_z_order),
        (SLIDE_BUILDS_FIELD, edit.append_builds),
        (SLIDE_BUILD_CHUNKS_FIELD, edit.append_build_chunks),
    ] {
        for &identifier in values {
            output_bytes = checked_add_output(
                output_bytes,
                length_field_size(field, reference_encoded_len(identifier))?,
                options,
            )?;
            budget.charge_work(size_of::<u64>())?;
        }
    }
    Ok(output_bytes)
}

pub(super) fn emit_slide(
    source: &[u8],
    snapshot: &SlideLifecycleSnapshot<'_>,
    edit: SlideLifecycleEdit<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    charge_slide_lookup_work(snapshot, edit, budget, 1)?;
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        let selected = matches!(
            field.number,
            SLIDE_OWNED_DRAWABLES_FIELD
                | SLIDE_DRAWABLES_Z_ORDER_FIELD
                | SLIDE_BUILDS_FIELD
                | SLIDE_BUILD_CHUNKS_FIELD
        );
        if !selected {
            output.extend_from_slice(field.raw);
            continue;
        }
        let payload = field.bytes("slide repeated reference")?;
        let reference = parse_reference(payload, options, parser.budget, 2)?;
        if should_remove(edit.remove_identifiers, reference.identifier()) {
            continue;
        }
        if let Some(target) = find_remap(edit.remap_identifiers, reference.identifier()) {
            emit_rewritten_length_field(
                field.number,
                payload,
                Some(target),
                options,
                parser.budget,
                output,
            )?;
        } else {
            output.extend_from_slice(field.raw);
        }
    }
    for (field, values) in [
        (SLIDE_OWNED_DRAWABLES_FIELD, edit.append_owned_drawables),
        (SLIDE_DRAWABLES_Z_ORDER_FIELD, edit.append_drawables_z_order),
        (SLIDE_BUILDS_FIELD, edit.append_builds),
        (SLIDE_BUILD_CHUNKS_FIELD, edit.append_build_chunks),
    ] {
        for &identifier in values {
            emit_reference_field(field, identifier, output);
        }
    }
    Ok(())
}

pub(super) fn checked_add_output(
    current: usize,
    addition: usize,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let output = current
        .checked_add(addition)
        .ok_or_else(DecodeError::invalid)?;
    if output > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::OutputBytes {
            observed: output,
            maximum: options.max_output_bytes,
        }));
    }
    Ok(output)
}

fn length_field_size(field: u32, payload: usize) -> Result<usize, DecodeError> {
    encoded_varint_len((u64::from(field) << 3) | 2)
        .checked_add(encoded_varint_len(
            u64::try_from(payload).map_err(|_| DecodeError::invalid())?,
        ))
        .and_then(|value| value.checked_add(payload))
        .ok_or_else(DecodeError::invalid)
}

fn reference_encoded_len(identifier: u64) -> usize {
    varint_field_size(REFERENCE_IDENTIFIER_FIELD, identifier)
}

pub(super) fn varint_field_size(field: u32, value: u64) -> usize {
    encoded_varint_len(u64::from(field) << 3).saturating_add(encoded_varint_len(value))
}

pub(super) fn reserve_output(size: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(size)
        .map_err(|_| DecodeError::allocation("lifecycle output"))?;
    Ok(output)
}

pub(super) fn ensure_output(
    output_bytes: usize,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if output_bytes > options.max_output_bytes {
        Err(DecodeError::limited(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }))
    } else {
        Ok(())
    }
}

pub(super) fn charge_rewrite_reserve(
    budget: &mut Budget,
    output_bytes: usize,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let reserve = output_bytes
        .checked_mul(4)
        .ok_or_else(DecodeError::invalid)?;
    budget.charge_work(reserve)?;
    if budget.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: budget.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(())
}

fn measure_reference(
    source: &[u8],
    replacement: Option<u64>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output = 0usize;
    while let Some(field) = parser.next()? {
        let size = if field.number == REFERENCE_IDENTIFIER_FIELD {
            let value = field.varint("TSP.Reference.identifier")?;
            let replacement = replacement.unwrap_or(value);
            varint_field_size(REFERENCE_IDENTIFIER_FIELD, replacement)
        } else {
            field.raw.len()
        };
        output = output.checked_add(size).ok_or_else(DecodeError::invalid)?;
    }
    Ok(output)
}

fn emit_rewritten_reference(
    source: &[u8],
    replacement: Option<u64>,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        if field.number == REFERENCE_IDENTIFIER_FIELD {
            let value = field.varint("TSP.Reference.identifier")?;
            emit_varint_field(
                REFERENCE_IDENTIFIER_FIELD,
                replacement.unwrap_or(value),
                output,
            );
        } else {
            output.extend_from_slice(field.raw);
        }
    }
    Ok(())
}

fn emit_rewritten_length_field(
    field: u32,
    source: &[u8],
    replacement: Option<u64>,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let payload_size = measure_reference(source, replacement, options, budget)?;
    emit_key_and_length(field, payload_size, output);
    emit_rewritten_reference(source, replacement, options, budget, output)
}

fn emit_reference_field(field: u32, identifier: u64, output: &mut Vec<u8>) {
    let payload_size = reference_encoded_len(identifier);
    emit_key_and_length(field, payload_size, output);
    emit_varint_field(REFERENCE_IDENTIFIER_FIELD, identifier, output);
}

pub(super) fn measure_build(
    source: &[u8],
    rewrite: IdentifierRewrite,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output = 0usize;
    while let Some(field) = parser.next()? {
        let size = if field.number == BUILD_DRAWABLE_FIELD {
            let payload = field.bytes("KN.BuildArchive.drawable")?;
            length_field_size(
                BUILD_DRAWABLE_FIELD,
                measure_reference(payload, Some(rewrite.target()), options, parser.budget)?,
            )?
        } else {
            field.raw.len()
        };
        output = output.checked_add(size).ok_or_else(DecodeError::invalid)?;
    }
    Ok(output)
}

pub(super) fn emit_build(
    source: &[u8],
    rewrite: IdentifierRewrite,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        if field.number != BUILD_DRAWABLE_FIELD {
            output.extend_from_slice(field.raw);
            continue;
        }
        let payload = field.bytes("KN.BuildArchive.drawable")?;
        let payload_size =
            measure_reference(payload, Some(rewrite.target()), options, parser.budget)?;
        emit_key_and_length(BUILD_DRAWABLE_FIELD, payload_size, output);
        emit_rewritten_reference(
            payload,
            Some(rewrite.target()),
            options,
            parser.budget,
            output,
        )?;
    }
    Ok(())
}

pub(super) fn measure_build_chunk(
    source: &[u8],
    edit: BuildChunkLifecycleEdit,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output = 0usize;
    while let Some(field) = parser.next()? {
        let size = match field.number {
            CHUNK_BUILD_FIELD if edit.build.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.build")?;
                length_field_size(
                    CHUNK_BUILD_FIELD,
                    measure_reference(
                        payload,
                        Some(edit.build.ok_or_else(DecodeError::invalid)?.target()),
                        options,
                        parser.budget,
                    )?,
                )?
            },
            CHUNK_IDENTIFIER_FIELD if edit.uuid.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.buildChunkIdentifier")?;
                length_field_size(
                    CHUNK_IDENTIFIER_FIELD,
                    measure_chunk_identifier(payload, edit.uuid, options, parser.budget)?,
                )?
            },
            CHUNK_BUILD_ID_FIELD if edit.uuid.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.buildId")?;
                length_field_size(
                    CHUNK_BUILD_ID_FIELD,
                    measure_uuid(payload, edit.uuid, options, parser.budget)?,
                )?
            },
            _ => field.raw.len(),
        };
        output = output.checked_add(size).ok_or_else(DecodeError::invalid)?;
    }
    Ok(output)
}

pub(super) fn emit_build_chunk(
    source: &[u8],
    edit: BuildChunkLifecycleEdit,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        match field.number {
            CHUNK_BUILD_FIELD if edit.build.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.build")?;
                let rewrite = edit.build.ok_or_else(DecodeError::invalid)?;
                let payload_size =
                    measure_reference(payload, Some(rewrite.target()), options, parser.budget)?;
                emit_key_and_length(CHUNK_BUILD_FIELD, payload_size, output);
                emit_rewritten_reference(
                    payload,
                    Some(rewrite.target()),
                    options,
                    parser.budget,
                    output,
                )?;
            },
            CHUNK_IDENTIFIER_FIELD if edit.uuid.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.buildChunkIdentifier")?;
                let payload_size =
                    measure_chunk_identifier(payload, edit.uuid, options, parser.budget)?;
                emit_key_and_length(CHUNK_IDENTIFIER_FIELD, payload_size, output);
                emit_chunk_identifier(payload, edit.uuid, options, parser.budget, output)?;
            },
            CHUNK_BUILD_ID_FIELD if edit.uuid.is_some() => {
                let payload = field.bytes("KN.BuildChunkArchive.buildId")?;
                let payload_size = measure_uuid(payload, edit.uuid, options, parser.budget)?;
                emit_key_and_length(CHUNK_BUILD_ID_FIELD, payload_size, output);
                emit_uuid(payload, edit.uuid, options, parser.budget, output)?;
            },
            _ => output.extend_from_slice(field.raw),
        }
    }
    Ok(())
}

fn measure_uuid(
    source: &[u8],
    rewrite: Option<UuidRewrite>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output = 0usize;
    while let Some(field) = parser.next()? {
        let size = match field.number {
            UUID_LOWER_FIELD => {
                let value = field.varint("TSP.UUID.lower")?;
                let value = rewrite.map_or(value, |rewrite| rewrite.target().lower());
                varint_field_size(UUID_LOWER_FIELD, value)
            },
            UUID_UPPER_FIELD => {
                let value = field.varint("TSP.UUID.upper")?;
                let value = rewrite.map_or(value, |rewrite| rewrite.target().upper());
                varint_field_size(UUID_UPPER_FIELD, value)
            },
            _ => field.raw.len(),
        };
        output = output.checked_add(size).ok_or_else(DecodeError::invalid)?;
    }
    Ok(output)
}

fn emit_uuid(
    source: &[u8],
    rewrite: Option<UuidRewrite>,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        match field.number {
            UUID_LOWER_FIELD => {
                let value = field.varint("TSP.UUID.lower")?;
                emit_varint_field(
                    UUID_LOWER_FIELD,
                    rewrite.map_or(value, |rewrite| rewrite.target().lower()),
                    output,
                );
            },
            UUID_UPPER_FIELD => {
                let value = field.varint("TSP.UUID.upper")?;
                emit_varint_field(
                    UUID_UPPER_FIELD,
                    rewrite.map_or(value, |rewrite| rewrite.target().upper()),
                    output,
                );
            },
            _ => output.extend_from_slice(field.raw),
        }
    }
    Ok(())
}

fn measure_chunk_identifier(
    source: &[u8],
    rewrite: Option<UuidRewrite>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut output = 0usize;
    while let Some(field) = parser.next()? {
        let size = if field.number == CHUNK_IDENTIFIER_UUID_FIELD {
            let payload = field.bytes("KN.BuildChunkIdentifierArchive.buildId")?;
            length_field_size(
                CHUNK_IDENTIFIER_UUID_FIELD,
                measure_uuid(payload, rewrite, options, parser.budget)?,
            )?
        } else {
            field.raw.len()
        };
        output = output.checked_add(size).ok_or_else(DecodeError::invalid)?;
    }
    Ok(output)
}

fn emit_chunk_identifier(
    source: &[u8],
    rewrite: Option<UuidRewrite>,
    options: DecodeOptions,
    budget: &mut Budget,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    while let Some(field) = parser.next()? {
        if field.number != CHUNK_IDENTIFIER_UUID_FIELD {
            output.extend_from_slice(field.raw);
            continue;
        }
        let payload = field.bytes("KN.BuildChunkIdentifierArchive.buildId")?;
        let payload_size = measure_uuid(payload, rewrite, options, parser.budget)?;
        emit_key_and_length(CHUNK_IDENTIFIER_UUID_FIELD, payload_size, output);
        emit_uuid(payload, rewrite, options, parser.budget, output)?;
    }
    Ok(())
}

fn emit_key_and_length(field: u32, payload: usize, output: &mut Vec<u8>) {
    emit_varint((u64::from(field) << 3) | 2, output);
    emit_varint(payload as u64, output);
}

pub(super) fn emit_varint_field(field: u32, value: u64, output: &mut Vec<u8>) {
    emit_varint(u64::from(field) << 3, output);
    emit_varint(value, output);
}

fn emit_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
