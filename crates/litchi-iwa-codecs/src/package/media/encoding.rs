use super::{
    DATA_DIGEST_FIELD, DATA_FILE_NAME_FIELD, DATA_IDENTIFIER_FIELD, DATA_MATERIALIZED_LENGTH_FIELD,
    DATA_PREFERRED_NAME_FIELD, DataInfoAddition, DataInfoContentReplacement, DecodeLimit,
    InvalidReason, OWNER_COUNT_FIELD, OWNER_OBJECT_IDENTIFIER_FIELD, ROOT_DATA_INFO_FIELD,
    RewriteError, encoded_len, field_bytes, fields, map_decode,
};

pub(super) trait Sink {
    fn emit(&mut self, bytes: &[u8], maximum: usize) -> Result<(), RewriteError>;
}

pub(super) struct CountSink {
    pub(super) len: usize,
}

impl Sink for CountSink {
    fn emit(&mut self, bytes: &[u8], maximum: usize) -> Result<(), RewriteError> {
        self.len = self
            .len
            .checked_add(bytes.len())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        let _ = maximum;
        Ok(())
    }
}

pub(super) struct VecSink<'a> {
    pub(super) output: &'a mut Vec<u8>,
}

impl Sink for VecSink<'_> {
    fn emit(&mut self, bytes: &[u8], maximum: usize) -> Result<(), RewriteError> {
        let next = self
            .output
            .len()
            .checked_add(bytes.len())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if next > maximum {
            return Err(RewriteError::limited(DecodeLimit::OutputBytes {
                observed: next,
                maximum,
            }));
        }
        self.output.extend_from_slice(bytes);
        Ok(())
    }
}

fn emit_varint<S: Sink>(sink: &mut S, mut value: u64, maximum: usize) -> Result<(), RewriteError> {
    let mut bytes = [0u8; 10];
    let mut length = 0usize;
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        bytes[length] = byte;
        length += 1;
        if value == 0 {
            return sink.emit(&bytes[..length], maximum);
        }
        if length == bytes.len() {
            return Err(RewriteError::invalid(InvalidReason::MalformedWire));
        }
    }
}

pub(super) fn emit_field_header<S: Sink>(
    sink: &mut S,
    number: u32,
    wire_type: u8,
    payload_len: usize,
    maximum: usize,
) -> Result<(), RewriteError> {
    let key = (u64::from(number) << 3) | u64::from(wire_type);
    emit_varint(sink, key, maximum)?;
    if wire_type == 2 {
        let length = u64::try_from(payload_len)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
        emit_varint(sink, length, maximum)?;
    }
    Ok(())
}

pub(super) fn emit_varint_field<S: Sink>(
    sink: &mut S,
    number: u32,
    value: u64,
    maximum: usize,
) -> Result<(), RewriteError> {
    emit_field_header(sink, number, 0, 0, maximum)?;
    emit_varint(sink, value, maximum)
}

fn emit_bytes_field<S: Sink>(
    sink: &mut S,
    number: u32,
    payload: &[u8],
    maximum: usize,
) -> Result<(), RewriteError> {
    emit_field_header(sink, number, 2, payload.len(), maximum)?;
    sink.emit(payload, maximum)
}

pub(super) fn emit_owner<S: Sink>(
    sink: &mut S,
    object_identifier: u64,
    count: u32,
    maximum: usize,
) -> Result<(), RewriteError> {
    let object_field_len = encoded_len(u64::from(OWNER_OBJECT_IDENTIFIER_FIELD) << 3)
        .checked_add(encoded_len(object_identifier))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let count_field_len = encoded_len(u64::from(OWNER_COUNT_FIELD) << 3)
        .checked_add(encoded_len(u64::from(count)))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let nested_len = object_field_len
        .checked_add(count_field_len)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    emit_field_header(sink, OWNER_COUNT_FIELD, 2, nested_len, maximum)?;
    emit_varint_field(
        sink,
        OWNER_OBJECT_IDENTIFIER_FIELD,
        object_identifier,
        maximum,
    )?;
    emit_varint_field(sink, OWNER_COUNT_FIELD, u64::from(count), maximum)
}

pub(super) fn emit_data_info<S: Sink>(
    sink: &mut S,
    addition: DataInfoAddition<'_>,
    maximum: usize,
) -> Result<(), RewriteError> {
    let mut nested = CountSink { len: 0 };
    emit_varint_field(
        &mut nested,
        DATA_IDENTIFIER_FIELD,
        addition.identifier,
        usize::MAX,
    )?;
    emit_bytes_field(&mut nested, DATA_DIGEST_FIELD, addition.digest, usize::MAX)?;
    emit_bytes_field(
        &mut nested,
        DATA_PREFERRED_NAME_FIELD,
        addition.preferred_file_name.as_bytes(),
        usize::MAX,
    )?;
    if let Some(file_name) = addition.file_name {
        emit_bytes_field(
            &mut nested,
            DATA_FILE_NAME_FIELD,
            file_name.as_bytes(),
            usize::MAX,
        )?;
    }
    if let Some(length) = addition.materialized_length {
        emit_varint_field(
            &mut nested,
            DATA_MATERIALIZED_LENGTH_FIELD,
            length,
            usize::MAX,
        )?;
    }
    emit_field_header(sink, ROOT_DATA_INFO_FIELD, 2, nested.len, maximum)?;
    emit_varint_field(sink, DATA_IDENTIFIER_FIELD, addition.identifier, maximum)?;
    emit_bytes_field(sink, DATA_DIGEST_FIELD, addition.digest, maximum)?;
    emit_bytes_field(
        sink,
        DATA_PREFERRED_NAME_FIELD,
        addition.preferred_file_name.as_bytes(),
        maximum,
    )?;
    if let Some(file_name) = addition.file_name {
        emit_bytes_field(sink, DATA_FILE_NAME_FIELD, file_name.as_bytes(), maximum)?;
    }
    if let Some(length) = addition.materialized_length {
        emit_varint_field(sink, DATA_MATERIALIZED_LENGTH_FIELD, length, maximum)?;
    }
    Ok(())
}

pub(super) fn data_replacement_for<'source>(
    replacements: &[DataInfoContentReplacement<'source>],
    identifier: u64,
) -> Option<DataInfoContentReplacement<'source>> {
    replacements
        .iter()
        .copied()
        .find(|replacement| replacement.identifier == identifier)
}

/// Rewrite only DataInfo fields 2 and 18.  Every other field is emitted from
/// its original span, including optional native metadata and unknown future
/// fields (the latter are rejected before this helper can be selected).
pub(super) fn emit_rewritten_data_info<S: Sink>(
    sink: &mut S,
    payload: &[u8],
    replacement: DataInfoContentReplacement<'_>,
    maximum: usize,
) -> Result<(), RewriteError> {
    let mut nested = CountSink { len: 0 };
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        match field.number {
            DATA_DIGEST_FIELD => emit_bytes_field(
                &mut nested,
                DATA_DIGEST_FIELD,
                replacement.replacement_digest,
                usize::MAX,
            )?,
            DATA_MATERIALIZED_LENGTH_FIELD => emit_varint_field(
                &mut nested,
                DATA_MATERIALIZED_LENGTH_FIELD,
                replacement.replacement_materialized_length,
                usize::MAX,
            )?,
            _ => nested.emit(field_bytes(payload, field), usize::MAX)?,
        }
    }
    emit_field_header(sink, ROOT_DATA_INFO_FIELD, 2, nested.len, maximum)?;
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        match field.number {
            DATA_DIGEST_FIELD => emit_bytes_field(
                sink,
                DATA_DIGEST_FIELD,
                replacement.replacement_digest,
                maximum,
            )?,
            DATA_MATERIALIZED_LENGTH_FIELD => emit_varint_field(
                sink,
                DATA_MATERIALIZED_LENGTH_FIELD,
                replacement.replacement_materialized_length,
                maximum,
            )?,
            _ => sink.emit(field_bytes(payload, field), maximum)?,
        }
    }
    Ok(())
}
