use super::{
    Account, GRID_ROW_FIELD, GRID_VALUE_FIELD, MODERN_CHART_EXTENSION_FIELD, MODERN_GRID_FIELD,
    RawField, RewriteError, next_raw_field, plan_chart, plan_grid, plan_row, plan_value,
};

pub(super) fn emit_root<S: Sink>(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    sink: &mut S,
    account: &mut Account,
) -> Result<(), RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != MODERN_CHART_EXTENSION_FIELD {
            write(sink, account, &source[field.start..field.end])?;
            continue;
        }
        let payload = field.payload()?;
        let plan = plan_chart(payload, values, account)?;
        write_length_prefix(sink, account, source, &field, plan.output_len)?;
        emit_chart(payload, values, sink, account)?;
    }
    Ok(())
}

fn emit_chart<S: Sink>(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    sink: &mut S,
    account: &mut Account,
) -> Result<(), RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != MODERN_GRID_FIELD {
            write(sink, account, &source[field.start..field.end])?;
            continue;
        }
        let payload = field.payload()?;
        let plan = plan_grid(payload, values, account)?;
        write_length_prefix(sink, account, source, &field, plan.output_len)?;
        emit_grid(payload, values, sink, account)?;
    }
    Ok(())
}

fn emit_grid<S: Sink>(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    sink: &mut S,
    account: &mut Account,
) -> Result<(), RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut row_index = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_ROW_FIELD {
            write(sink, account, &source[field.start..field.end])?;
            continue;
        }
        let payload = field.payload()?;
        let request = values.get(row_index).ok_or(RewriteError::projection())?;
        let plan = plan_row(payload, request, account)?;
        write_length_prefix(sink, account, source, &field, plan.output_len)?;
        emit_row(payload, request, sink, account)?;
        row_index = row_index.checked_add(1).ok_or(RewriteError::projection())?;
    }
    if row_index != values.len() {
        return Err(RewriteError::projection());
    }
    Ok(())
}

fn emit_row<S: Sink>(
    source: &[u8],
    request: &[Option<f64>],
    sink: &mut S,
    account: &mut Account,
) -> Result<(), RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut column = 0usize;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_VALUE_FIELD {
            write(sink, account, &source[field.start..field.end])?;
            continue;
        }
        let payload = field.payload()?;
        let target = *request.get(column).ok_or(RewriteError::projection())?;
        let plan = plan_value(payload, target, account)?;
        if !plan.changed {
            write(sink, account, &source[field.start..field.end])?;
        } else {
            write_length_prefix(sink, account, source, &field, plan.output_len)?;
            emit_value(payload, target, sink, account)?;
        }
        column = column.checked_add(1).ok_or(RewriteError::projection())?;
    }
    if column != request.len() {
        return Err(RewriteError::projection());
    }
    Ok(())
}

fn emit_value<S: Sink>(
    source: &[u8],
    target: Option<f64>,
    sink: &mut S,
    account: &mut Account,
) -> Result<(), RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut numeric = false;
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_VALUE_FIELD {
            write(sink, account, &source[field.start..field.end])?;
            continue;
        }
        if field.wire_type != 1 || field.value_len() != 8 || numeric {
            return Err(RewriteError::projection());
        }
        numeric = true;
        let current = f64::from_le_bytes(field.fixed64_bytes(source)?);
        if let Some(target) = target {
            write(sink, account, &source[field.start..field.value_start])?;
            write(sink, account, &target.to_le_bytes())?;
        }
        let _ = current;
    }
    if target.is_some() && !numeric {
        account.synthetic_field()?;
        write(sink, account, &[(GRID_VALUE_FIELD << 3 | 1) as u8])?;
        write(sink, account, &target.unwrap_or_default().to_le_bytes())?;
    }
    Ok(())
}

pub(super) trait Sink {
    fn append(&mut self, bytes: &[u8]) -> Result<(), RewriteError>;
}

#[derive(Debug, Default)]
pub(super) struct MeasureSink {
    pub(super) len: usize,
}

impl Sink for MeasureSink {
    fn append(&mut self, bytes: &[u8]) -> Result<(), RewriteError> {
        self.len = self
            .len
            .checked_add(bytes.len())
            .ok_or(RewriteError::projection())?;
        Ok(())
    }
}

#[derive(Debug)]
pub(super) struct VecSink {
    pub(super) output: Vec<u8>,
}

impl Sink for VecSink {
    fn append(&mut self, bytes: &[u8]) -> Result<(), RewriteError> {
        self.output.extend_from_slice(bytes);
        Ok(())
    }
}

fn write<S: Sink>(sink: &mut S, account: &mut Account, bytes: &[u8]) -> Result<(), RewriteError> {
    sink.append(bytes)?;
    account.output(bytes.len())
}

pub(super) fn add_len(left: usize, right: usize) -> Result<usize, RewriteError> {
    left.checked_add(right).ok_or(RewriteError::projection())
}

pub(super) fn length_field_len(
    field: &RawField<'_>,
    payload_len: usize,
) -> Result<usize, RewriteError> {
    field
        .tag_len()
        .checked_add(varint_len(payload_len))
        .and_then(|length| length.checked_add(payload_len))
        .ok_or(RewriteError::projection())
}

fn write_length_prefix<S: Sink>(
    sink: &mut S,
    account: &mut Account,
    source: &[u8],
    field: &RawField<'_>,
    payload_len: usize,
) -> Result<(), RewriteError> {
    write(sink, account, &source[field.start..field.tag_end])?;
    let mut encoded = [0u8; 10];
    let length = encode_varint(payload_len as u64, &mut encoded);
    write(sink, account, &encoded[..length])
}

fn varint_len(mut value: usize) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn encode_varint(mut value: u64, output: &mut [u8; 10]) -> usize {
    let mut index = 0usize;
    while value >= 0x80 {
        output[index] = (value as u8 & 0x7f) | 0x80;
        value >>= 7;
        index += 1;
    }
    output[index] = value as u8;
    index + 1
}
