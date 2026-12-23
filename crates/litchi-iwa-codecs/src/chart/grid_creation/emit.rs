use super::{
    ChartGridCreationRequest, ENTRY_INDEX_FIELD, ENTRY_UNIQUE_ID_FIELD, EncodeError, EncodeLimit,
    ExecutionRequirements, GRID_COLUMN_NAME_FIELD, GRID_ID_MAP_FIELD, GRID_ROW_FIELD,
    GRID_ROW_NAME_FIELD, GRID_VALUE_FIELD, ID_MAP_COLUMN_FIELD, ID_MAP_ROW_FIELD, InvalidInput,
    UUID_BYTES, UUID_PREFIX, UUID_SUFFIX_MASK, WIRE_LENGTH_DELIMITED, WIRE_VARINT,
};
use buffa::ViewEncode as _;
use litchi_iwa_protos::buffa_chart_data_generated::LitchiIwaProjection as projection;

pub(super) fn emit_request(
    request: ChartGridCreationRequest<'_>,
    requirements: ExecutionRequirements,
    output: &mut Vec<u8>,
    scalar_cache: &mut buffa::SizeCache,
) -> Result<(), EncodeError> {
    for label in request.row_labels {
        emit_bytes_field(GRID_ROW_NAME_FIELD, label.as_bytes(), output);
    }
    for label in request.column_labels {
        emit_bytes_field(GRID_COLUMN_NAME_FIELD, label.as_bytes(), output);
    }
    for row in request.values {
        let row_payload = row.iter().try_fold(0usize, |length, value| {
            let scalar_bytes = scalar_value_encoded_len(*value)?;
            let value_bytes = message_field_len(GRID_VALUE_FIELD, scalar_bytes)?;
            length.checked_add(value_bytes).ok_or_else(|| {
                overflow_limit(EncodeLimit::Output {
                    observed: usize::MAX,
                    maximum: requirements.output_bytes,
                })
            })
        })?;
        emit_message_prefix(GRID_ROW_FIELD, row_payload, output);
        for value in row {
            emit_grid_value(*value, output, scalar_cache)?;
        }
    }

    let mut map_payload = 0usize;
    for (field, count) in [
        (ID_MAP_ROW_FIELD, request.row_labels.len()),
        (ID_MAP_COLUMN_FIELD, request.column_labels.len()),
    ] {
        for index in 0..count {
            map_payload = map_payload
                .checked_add(message_field_len(field, entry_payload_len(index as u64)?)?)
                .ok_or_else(|| {
                    overflow_limit(EncodeLimit::Output {
                        observed: usize::MAX,
                        maximum: requirements.output_bytes,
                    })
                })?;
        }
    }
    emit_message_prefix(GRID_ID_MAP_FIELD, map_payload, output);
    for (field, count, axis_offset) in [
        (ID_MAP_ROW_FIELD, request.row_labels.len(), 0u64),
        (ID_MAP_COLUMN_FIELD, request.column_labels.len(), 1u64 << 47),
    ] {
        for index in 0..count {
            let index = u32::try_from(index).map_err(|_| {
                EncodeError::InvalidInput(InvalidInput::IndexTooLarge {
                    axis: if axis_offset == 0 { "row" } else { "column" },
                    index,
                })
            })?;
            emit_entry(field, request.seed, axis_offset, index, output)?;
        }
    }
    Ok(())
}

fn emit_grid_value(
    value: Option<f64>,
    output: &mut Vec<u8>,
    scalar_cache: &mut buffa::SizeCache,
) -> Result<(), EncodeError> {
    let scalar_bytes = scalar_value_encoded_len(value)?;
    emit_message_prefix(GRID_VALUE_FIELD, scalar_bytes, output);
    let before = output.len();
    let view: projection::GridValueView<'static> = projection::GridValueView {
        numeric_value: value,
        ..Default::default()
    };
    let encoded = view.try_encode_bounded_with_cache(9, scalar_cache, output)?;
    if usize::try_from(encoded).ok() != Some(scalar_bytes)
        || output.len().checked_sub(before) != Some(scalar_bytes)
    {
        return Err(EncodeError::Verification);
    }
    Ok(())
}

pub(super) fn scalar_value_encoded_len(value: Option<f64>) -> Result<usize, EncodeError> {
    let view: projection::GridValueView<'static> = projection::GridValueView {
        numeric_value: value,
        ..Default::default()
    };
    usize::try_from(view.try_encoded_len()?).map_err(|_| EncodeError::Verification)
}

fn emit_entry(
    field: u32,
    seed: u64,
    axis_offset: u64,
    index: u32,
    output: &mut Vec<u8>,
) -> Result<(), EncodeError> {
    let payload_len = entry_payload_len(u64::from(index))?;
    emit_message_prefix(field, payload_len, output);
    emit_bytes_prefix(ENTRY_UNIQUE_ID_FIELD, UUID_BYTES, output);
    emit_uuid(
        seed.wrapping_add(axis_offset)
            .wrapping_add(u64::from(index)),
        output,
    );
    emit_varint_field(ENTRY_INDEX_FIELD, u64::from(index), output);
    Ok(())
}

fn emit_uuid(seed: u64, output: &mut Vec<u8>) {
    output.extend_from_slice(UUID_PREFIX);
    let suffix = seed & UUID_SUFFIX_MASK;
    for shift in (0..12).rev() {
        let nibble = ((suffix >> (shift * 4)) & 0x0f) as u8;
        output.push(if nibble < 10 {
            b'0' + nibble
        } else {
            b'A' + (nibble - 10)
        });
    }
}

fn emit_bytes_field(field: u32, bytes: &[u8], output: &mut Vec<u8>) {
    emit_bytes_prefix(field, bytes.len(), output);
    output.extend_from_slice(bytes);
}

fn emit_bytes_prefix(field: u32, length: usize, output: &mut Vec<u8>) {
    emit_key(field, WIRE_LENGTH_DELIMITED, output);
    emit_varint(length as u64, output);
}

fn emit_message_prefix(field: u32, length: usize, output: &mut Vec<u8>) {
    emit_bytes_prefix(field, length, output);
}

fn emit_varint_field(field: u32, value: u64, output: &mut Vec<u8>) {
    emit_key(field, WIRE_VARINT, output);
    emit_varint(value, output);
}

fn emit_key(field: u32, wire_type: u8, output: &mut Vec<u8>) {
    emit_varint((u64::from(field) << 3) | u64::from(wire_type), output);
}

fn emit_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

pub(super) fn entry_payload_len(index: u64) -> Result<usize, EncodeError> {
    checked_add(
        string_field_len(ENTRY_UNIQUE_ID_FIELD, UUID_BYTES)?,
        varint_field_len(ENTRY_INDEX_FIELD, index),
        EncodeLimit::Output {
            observed: usize::MAX,
            maximum: usize::MAX,
        },
    )
}

pub(super) fn string_field_len(field: u32, length: usize) -> Result<usize, EncodeError> {
    message_field_len(field, length)
}

pub(super) fn message_field_len(field: u32, payload_length: usize) -> Result<usize, EncodeError> {
    let payload_length = u64::try_from(payload_length).map_err(|_| EncodeError::Verification)?;
    checked_add(
        checked_add(
            varint_len((u64::from(field) << 3) | u64::from(WIRE_LENGTH_DELIMITED)),
            varint_len(payload_length),
            EncodeLimit::Output {
                observed: usize::MAX,
                maximum: usize::MAX,
            },
        )?,
        payload_length as usize,
        EncodeLimit::Output {
            observed: usize::MAX,
            maximum: usize::MAX,
        },
    )
}

pub(super) fn varint_field_len(field: u32, value: u64) -> usize {
    varint_len((u64::from(field) << 3) | u64::from(WIRE_VARINT)) + varint_len(value)
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn checked_add(
    left: usize,
    right: usize,
    limit: EncodeLimit,
) -> Result<usize, EncodeError> {
    left.checked_add(right).ok_or(EncodeError::Limit(limit))
}

pub(super) fn overflow_limit(limit: EncodeLimit) -> EncodeError {
    EncodeError::Limit(limit)
}
