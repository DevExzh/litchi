use super::{
    DecodeError, DecodeLimit, FormulaWriteAxis, FormulaWriteAxisReference,
    FormulaWriteCellReference, FormulaWriteContext, FormulaWriteNode, FormulaWriteOwnerUid,
    InvalidReason, ResolvedFormulaWriteOwner, absolute_range_len, category_payload, cfuuid_len,
    colon_tract_len, cross_extra_len, encoded_axis_len, formula_decimal128_parts, lowered_axis,
    malformed, relative_range_len, resolved_target, sticky_len, whole_axis_tract_len,
    write_node_kind, zigzag_encode_32,
};

pub(super) fn reserve_formula_output(size: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(size)
        .map_err(|_error| DecodeError::limited(DecodeLimit::Allocation { requested: size }))?;
    if output.capacity() != size {
        return Err(DecodeError::limited(DecodeLimit::Allocation {
            requested: output.capacity(),
        }));
    }
    Ok(output)
}

pub(super) fn encode_write_node_in(
    output: &mut Vec<u8>,
    node: &FormulaWriteNode<'_>,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(), DecodeError> {
    put_varint_field(output, 1, u64::from(write_node_kind(node)));
    match node {
        FormulaWriteNode::Number(value) => {
            put_key(output, 4, 1);
            output.extend_from_slice(&value.to_bits().to_le_bytes());
            let (low, high) = formula_decimal128_parts(*value)?;
            put_varint_field(output, 42, low);
            put_varint_field(output, 43, high);
        },
        FormulaWriteNode::Text(text) => put_bytes_field(output, 6, text.as_bytes())?,
        FormulaWriteNode::Boolean(value) => put_varint_field(output, 5, u64::from(*value)),
        FormulaWriteNode::CellReference { column, row } => {
            put_axis_field(output, 26, *column)?;
            put_axis_field(output, 27, *row)?;
        },
        FormulaWriteNode::ResolvedCellReference { owner, reference } => {
            let target = resolved_target(context, owners, *owner)?;
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            put_axis_field(
                output,
                26,
                lowered_axis(
                    reference.column,
                    context.host_column,
                    reference.column_absolute,
                )?,
            )?;
            put_axis_field(
                output,
                27,
                lowered_axis(reference.row, context.host_row, reference.row_absolute)?,
            )?;
            if let Some(uid) = target.uid {
                put_cross_extra_field(output, uid)?;
            }
        },
        FormulaWriteNode::ResolvedRange { owner, start, end } => {
            encode_colon_tract_node(output, *owner, *start, *end, context, owners)?;
        },
        FormulaWriteNode::WholeRows { owner, start, end } => {
            encode_whole_axis_node(output, *owner, *start, *end, true, context, owners)?;
        },
        FormulaWriteNode::WholeColumns { owner, start, end } => {
            encode_whole_axis_node(output, *owner, *start, *end, false, context, owners)?;
        },
        FormulaWriteNode::Function {
            identifier,
            argument_count,
        } => {
            put_varint_field(output, 2, u64::from(*identifier));
            put_varint_field(output, 3, u64::from(*argument_count));
        },
        FormulaWriteNode::CategoryReference(reference) => {
            put_bytes_field(output, 39, category_payload(*reference)?.as_bytes())?;
        },
        FormulaWriteNode::Binary(_)
        | FormulaWriteNode::Negation
        | FormulaWriteNode::Percent
        | FormulaWriteNode::BeginThunk
        | FormulaWriteNode::EndThunk
        | FormulaWriteNode::Range => {},
    }
    Ok(())
}

fn put_axis_field(
    output: &mut Vec<u8>,
    field: u32,
    axis: FormulaWriteAxis,
) -> Result<(), DecodeError> {
    put_key(output, field, 2);
    put_varint(
        output,
        u64::try_from(encoded_axis_len(axis)?).map_err(|_error| malformed())?,
    );
    put_varint_field(output, 1, u64::from(zigzag_encode_32(axis.coordinate)));
    put_varint_field(output, 2, u64::from(axis.absolute));
    Ok(())
}

fn put_cross_extra_field(
    output: &mut Vec<u8>,
    uid: FormulaWriteOwnerUid,
) -> Result<(), DecodeError> {
    put_key(output, 28, 2);
    put_varint(
        output,
        u64::try_from(cross_extra_len(uid)?).map_err(|_error| malformed())?,
    );
    put_key(output, 1, 2);
    put_varint(
        output,
        u64::try_from(cfuuid_len(uid)?).map_err(|_error| malformed())?,
    );
    for (field, word) in [
        (2, uid.lower as u32),
        (3, (uid.lower >> 32) as u32),
        (4, uid.upper as u32),
        (5, (uid.upper >> 32) as u32),
    ] {
        put_varint_field(output, field, u64::from(word));
    }
    Ok(())
}

fn put_sticky_field(
    output: &mut Vec<u8>,
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
) -> Result<(), DecodeError> {
    put_key(output, 33, 2);
    put_varint(
        output,
        u64::try_from(sticky_len()?).map_err(|_error| malformed())?,
    );
    put_varint_field(output, 1, u64::from(start.row_absolute));
    put_varint_field(output, 2, u64::from(start.column_absolute));
    put_varint_field(output, 3, u64::from(end.row_absolute));
    put_varint_field(output, 4, u64::from(end.column_absolute));
    Ok(())
}

fn put_relative_range_field(
    output: &mut Vec<u8>,
    field: u32,
    begin: i32,
    end: Option<i32>,
) -> Result<(), DecodeError> {
    put_key(output, field, 2);
    put_varint(
        output,
        u64::try_from(relative_range_len(begin, end)?).map_err(|_error| malformed())?,
    );
    put_varint_field(output, 1, begin as u64);
    if let Some(end) = end {
        put_varint_field(output, 2, end as u64);
    }
    Ok(())
}

fn put_absolute_range_field(
    output: &mut Vec<u8>,
    field: u32,
    begin: u32,
    end: Option<u32>,
) -> Result<(), DecodeError> {
    put_key(output, field, 2);
    put_varint(
        output,
        u64::try_from(absolute_range_len(begin, end)?).map_err(|_error| malformed())?,
    );
    put_varint_field(output, 1, u64::from(begin));
    if let Some(end) = end {
        put_varint_field(output, 2, u64::from(end));
    }
    Ok(())
}

fn encode_colon_tract_node(
    output: &mut Vec<u8>,
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(), DecodeError> {
    let target = resolved_target(context, owners, owner)?;
    let context = context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
    if let Some(uid) = target.uid {
        put_cross_extra_field(output, uid)?;
    }
    put_sticky_field(output, start, end)?;
    put_key(output, 40, 2);
    put_varint(
        output,
        u64::try_from(colon_tract_len(start, end, context)?).map_err(|_error| malformed())?,
    );
    put_axis_ranges(
        output,
        start.column,
        end.column,
        start.column_absolute,
        end.column_absolute,
        context.host_column,
        1,
        3,
    )?;
    put_axis_ranges(
        output,
        start.row,
        end.row,
        start.row_absolute,
        end.row_absolute,
        context.host_row,
        2,
        4,
    )?;
    put_varint_field(output, 5, 1);
    Ok(())
}

fn encode_whole_axis_node(
    output: &mut Vec<u8>,
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    rows: bool,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(), DecodeError> {
    let target = resolved_target(context, owners, owner)?;
    let context = context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
    if let Some(uid) = target.uid {
        put_cross_extra_field(output, uid)?;
    }
    let sticky_start = if rows {
        FormulaWriteCellReference::new(0, 0, start.absolute, false)
    } else {
        FormulaWriteCellReference::new(0, 0, false, start.absolute)
    };
    let sticky_end = if rows {
        FormulaWriteCellReference::new(0, 0, end.absolute, false)
    } else {
        FormulaWriteCellReference::new(0, 0, false, end.absolute)
    };
    put_sticky_field(output, sticky_start, sticky_end)?;
    put_key(output, 40, 2);
    put_varint(
        output,
        u64::try_from(whole_axis_tract_len(start, end, rows, context)?)
            .map_err(|_error| malformed())?,
    );
    let (host, relative_field, absolute_field, sentinel_field, sentinel) = if rows {
        (context.host_row, 2, 4, 3, i16::MAX as u32)
    } else {
        (context.host_column, 1, 3, 4, i32::MAX as u32)
    };
    put_axis_ranges(
        output,
        start.index,
        end.index,
        start.absolute,
        end.absolute,
        host,
        relative_field,
        absolute_field,
    )?;
    put_absolute_range_field(output, sentinel_field, sentinel, None)?;
    put_varint_field(output, 5, 1);
    Ok(())
}

fn put_axis_ranges(
    output: &mut Vec<u8>,
    start: u32,
    end: u32,
    start_absolute: bool,
    end_absolute: bool,
    host: u32,
    relative_field: u32,
    absolute_field: u32,
) -> Result<(), DecodeError> {
    match (start_absolute, end_absolute) {
        (false, false) => put_relative_range_field(
            output,
            relative_field,
            lowered_axis(start, host, false)?.coordinate,
            (end != start)
                .then(|| lowered_axis(end, host, false))
                .transpose()?
                .map(|axis| axis.coordinate),
        ),
        (true, true) => {
            put_absolute_range_field(output, absolute_field, start, (end != start).then_some(end))
        },
        (false, true) => {
            put_relative_range_field(
                output,
                relative_field,
                lowered_axis(start, host, false)?.coordinate,
                None,
            )?;
            put_absolute_range_field(output, absolute_field, end, None)
        },
        (true, false) => {
            put_relative_range_field(
                output,
                relative_field,
                lowered_axis(end, host, false)?.coordinate,
                None,
            )?;
            put_absolute_range_field(output, absolute_field, start, None)
        },
    }
}

fn put_bytes_field(output: &mut Vec<u8>, field: u32, value: &[u8]) -> Result<(), DecodeError> {
    put_key(output, field, 2);
    put_varint(
        output,
        u64::try_from(value.len()).map_err(|_error| malformed())?,
    );
    output.extend_from_slice(value);
    Ok(())
}

fn put_varint_field(output: &mut Vec<u8>, field: u32, value: u64) {
    put_key(output, field, 0);
    put_varint(output, value);
}

pub(super) fn put_key(output: &mut Vec<u8>, field: u32, wire: u8) {
    put_varint(output, (u64::from(field) << 3) | u64::from(wire));
}

pub(super) fn put_varint(output: &mut Vec<u8>, mut value: u64) {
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
