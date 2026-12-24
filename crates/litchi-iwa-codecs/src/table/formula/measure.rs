use super::{
    BinaryOperator, DecodeError, FormulaWriteAxis, FormulaWriteAxisReference,
    FormulaWriteCellReference, FormulaWriteContext, FormulaWriteNode, FormulaWriteOwnerUid,
    InvalidReason, ResolvedFormulaWriteOwner, category_archive_len, checked,
    formula_decimal128_parts, lowered_axis, malformed, resolved_target, varint_len,
    zigzag_encode_32,
};

pub(super) struct WireNodeRequirements {
    pub(super) ast_bytes: usize,
    pub(super) fields: usize,
    pub(super) max_depth: u32,
}

pub(super) fn wire_node_requirements(
    node: &FormulaWriteNode<'_>,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<WireNodeRequirements, DecodeError> {
    let node_bytes = encoded_write_node_len_in(node, context, owners)?;
    let direct_fields = match node {
        FormulaWriteNode::ResolvedCellReference { owner, .. }
        | FormulaWriteNode::ResolvedRange { owner, .. }
        | FormulaWriteNode::WholeRows { owner, .. }
        | FormulaWriteNode::WholeColumns { owner, .. } => 3 + usize::from(owner.is_some()),
        _ => write_node_field_count(node),
    };
    let nested_fields = match node {
        FormulaWriteNode::CellReference { .. } => 4,
        FormulaWriteNode::ResolvedCellReference { owner, .. } => {
            if owner.is_some() {
                9
            } else {
                4
            }
        },
        FormulaWriteNode::ResolvedRange { owner, start, end } => {
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            colon_nested_field_count(*owner, *start, *end, context)?
        },
        FormulaWriteNode::WholeRows { owner, start, end } => {
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            whole_axis_nested_field_count(*owner, *start, *end, true, context)?
        },
        FormulaWriteNode::WholeColumns { owner, start, end } => {
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            whole_axis_nested_field_count(*owner, *start, *end, false, context)?
        },
        // `category_ref`, its seven fields, and the fields of its three
        // UUIDs and preserve flags.
        FormulaWriteNode::CategoryReference(_) => 18,
        _ => 0,
    };
    if matches!(node, FormulaWriteNode::CategoryReference(_)) {
        return Ok(WireNodeRequirements {
            ast_bytes: length_delimited_field_len(1, node_bytes)?,
            fields: checked(checked(1, direct_fields)?, nested_fields)?,
            max_depth: 6,
        });
    }
    let resolved_deep = matches!(
        node,
        FormulaWriteNode::ResolvedCellReference { owner: Some(_), .. }
            | FormulaWriteNode::ResolvedRange { .. }
            | FormulaWriteNode::WholeRows { .. }
            | FormulaWriteNode::WholeColumns { .. }
    );
    Ok(WireNodeRequirements {
        ast_bytes: length_delimited_field_len(1, node_bytes)?,
        fields: checked(checked(1, direct_fields)?, nested_fields)?,
        max_depth: if matches!(
            node,
            FormulaWriteNode::CellReference { .. }
                | FormulaWriteNode::ResolvedCellReference { .. }
                | FormulaWriteNode::ResolvedRange { .. }
                | FormulaWriteNode::WholeRows { .. }
                | FormulaWriteNode::WholeColumns { .. }
        ) {
            if resolved_deep { 5 } else { 4 }
        } else {
            3
        },
    })
}

pub(super) fn cfuuid_len(uid: FormulaWriteOwnerUid) -> Result<usize, DecodeError> {
    [
        uid.lower as u32,
        (uid.lower >> 32) as u32,
        uid.upper as u32,
        (uid.upper >> 32) as u32,
    ]
    .into_iter()
    .enumerate()
    .try_fold(0usize, |length, (index, word)| {
        checked(
            length,
            varint_field_len(
                u32::try_from(index + 2).map_err(|_error| malformed())?,
                u64::from(word),
            )?,
        )
    })
}

pub(super) fn cross_extra_len(uid: FormulaWriteOwnerUid) -> Result<usize, DecodeError> {
    length_delimited_field_len(1, cfuuid_len(uid)?)
}

pub(super) fn sticky_len() -> Result<usize, DecodeError> {
    Ok(varint_field_len(1, 0)?
        + varint_field_len(2, 0)?
        + varint_field_len(3, 0)?
        + varint_field_len(4, 0)?)
}

pub(super) fn relative_range_len(begin: i32, end: Option<i32>) -> Result<usize, DecodeError> {
    let mut length = varint_field_len(1, begin as u64)?;
    if let Some(end) = end {
        length = checked(length, varint_field_len(2, end as u64)?)?;
    }
    Ok(length)
}

pub(super) fn absolute_range_len(begin: u32, end: Option<u32>) -> Result<usize, DecodeError> {
    let mut length = varint_field_len(1, u64::from(begin))?;
    if let Some(end) = end {
        length = checked(length, varint_field_len(2, u64::from(end))?)?;
    }
    Ok(length)
}

fn colon_tract_node_len(
    base: usize,
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    _axis: bool,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<usize, DecodeError> {
    let _target = resolved_target(context, owners, owner)?;
    let context = context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
    let tract = colon_tract_len(start, end, context)?;
    let mut length = checked(
        checked(base, length_delimited_field_len(33, sticky_len()?)?)?,
        length_delimited_field_len(40, tract)?,
    )?;
    if let Some(uid) = owner {
        length = checked(
            length,
            length_delimited_field_len(28, cross_extra_len(uid)?)?,
        )?;
    }
    Ok(length)
}

fn whole_axis_node_len(
    base: usize,
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    rows: bool,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<usize, DecodeError> {
    let _target = resolved_target(context, owners, owner)?;
    let context = context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
    let tract = whole_axis_tract_len(start, end, rows, context)?;
    let mut length = checked(
        checked(base, length_delimited_field_len(33, sticky_len()?)?)?,
        length_delimited_field_len(40, tract)?,
    )?;
    if let Some(uid) = owner {
        length = checked(
            length,
            length_delimited_field_len(28, cross_extra_len(uid)?)?,
        )?;
    }
    Ok(length)
}

pub(super) fn colon_tract_len(
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    context: FormulaWriteContext,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    length = checked(
        length,
        axis_ranges_len(
            start.column,
            end.column,
            start.column_absolute,
            end.column_absolute,
            context.host_column,
            1,
            3,
        )?,
    )?;
    length = checked(
        length,
        axis_ranges_len(
            start.row,
            end.row,
            start.row_absolute,
            end.row_absolute,
            context.host_row,
            2,
            4,
        )?,
    )?;
    checked(length, varint_field_len(5, 1)?)
}

pub(super) fn whole_axis_tract_len(
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    rows: bool,
    context: FormulaWriteContext,
) -> Result<usize, DecodeError> {
    let (host, relative_field, absolute_field, sentinel_field, sentinel) = if rows {
        (context.host_row, 2, 4, 3, i16::MAX as u32)
    } else {
        (context.host_column, 1, 3, 4, i32::MAX as u32)
    };
    let mut length = axis_ranges_len(
        start.index,
        end.index,
        start.absolute,
        end.absolute,
        host,
        relative_field,
        absolute_field,
    )?;
    length = checked(
        length,
        length_delimited_field_len(sentinel_field, absolute_range_len(sentinel, None)?)?,
    )?;
    checked(length, varint_field_len(5, 1)?)
}

fn range_message_field_count(end_present: bool) -> usize {
    if end_present { 2 } else { 1 }
}

fn axis_ranges_field_count(
    start: u32,
    end: u32,
    start_absolute: bool,
    end_absolute: bool,
) -> usize {
    match (start_absolute, end_absolute) {
        (false, false) | (true, true) => 1 + range_message_field_count(end != start),
        _ => 4,
    }
}

fn colon_nested_field_count(
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    _context: FormulaWriteContext,
) -> Result<usize, DecodeError> {
    // The AST field containing CrossTableExtra is counted by the caller;
    // these are its table-id field and the four CFUUID word fields.
    let owner_fields = if owner.is_some() { 5 } else { 0 };
    let sticky_fields = 4;
    let tract_fields = axis_ranges_field_count(
        start.column,
        end.column,
        start.column_absolute,
        end.column_absolute,
    )
    .checked_add(axis_ranges_field_count(
        start.row,
        end.row,
        start.row_absolute,
        end.row_absolute,
    ))
    .and_then(|value| value.checked_add(1))
    .ok_or_else(malformed)?;
    checked(checked(owner_fields, sticky_fields)?, tract_fields)
}

fn whole_axis_nested_field_count(
    owner: Option<FormulaWriteOwnerUid>,
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    _rows: bool,
    _context: FormulaWriteContext,
) -> Result<usize, DecodeError> {
    let owner_fields = if owner.is_some() { 5 } else { 0 };
    let sticky_fields = 4;
    let tract_fields =
        axis_ranges_field_count(start.index, end.index, start.absolute, end.absolute)
            .checked_add(3)
            .ok_or_else(malformed)?;
    checked(checked(owner_fields, sticky_fields)?, tract_fields)
}

fn axis_ranges_len(
    start: u32,
    end: u32,
    start_absolute: bool,
    end_absolute: bool,
    host: u32,
    relative_field: u32,
    absolute_field: u32,
) -> Result<usize, DecodeError> {
    let mut length = 0usize;
    match (start_absolute, end_absolute) {
        (false, false) => {
            let begin = lowered_axis(start, host, false)?.coordinate;
            let finish = (end != start)
                .then(|| lowered_axis(end, host, false))
                .transpose()?
                .map(|axis| axis.coordinate);
            length = checked(
                length,
                length_delimited_field_len(relative_field, relative_range_len(begin, finish)?)?,
            )?;
        },
        (true, true) => {
            length = checked(
                length,
                length_delimited_field_len(
                    absolute_field,
                    absolute_range_len(start, (end != start).then_some(end))?,
                )?,
            )?
        },
        (false, true) => {
            length = checked(
                length,
                length_delimited_field_len(
                    relative_field,
                    relative_range_len(lowered_axis(start, host, false)?.coordinate, None)?,
                )?,
            )?;
            length = checked(
                length,
                length_delimited_field_len(absolute_field, absolute_range_len(end, None)?)?,
            )?;
        },
        (true, false) => {
            length = checked(
                length,
                length_delimited_field_len(
                    relative_field,
                    relative_range_len(lowered_axis(end, host, false)?.coordinate, None)?,
                )?,
            )?;
            length = checked(
                length,
                length_delimited_field_len(absolute_field, absolute_range_len(start, None)?)?,
            )?;
        },
    }
    Ok(length)
}

pub(super) fn write_node_kind(node: &FormulaWriteNode<'_>) -> u32 {
    match node {
        FormulaWriteNode::Number(_) => 17,
        FormulaWriteNode::Text(_) => 19,
        FormulaWriteNode::Boolean(_) => 18,
        FormulaWriteNode::CellReference { .. } => 36,
        FormulaWriteNode::ResolvedCellReference { .. } => 36,
        FormulaWriteNode::ResolvedRange { .. }
        | FormulaWriteNode::WholeRows { .. }
        | FormulaWriteNode::WholeColumns { .. } => 67,
        FormulaWriteNode::Binary(operator) => match operator {
            BinaryOperator::Add => 1,
            BinaryOperator::Subtract => 2,
            BinaryOperator::Multiply => 3,
            BinaryOperator::Divide => 4,
            BinaryOperator::Power => 5,
            BinaryOperator::Concatenate => 6,
            BinaryOperator::GreaterThan => 7,
            BinaryOperator::GreaterThanOrEqual => 8,
            BinaryOperator::LessThan => 9,
            BinaryOperator::LessThanOrEqual => 10,
            BinaryOperator::Equal => 11,
            BinaryOperator::NotEqual => 12,
        },
        FormulaWriteNode::Negation => 13,
        FormulaWriteNode::Percent => 15,
        FormulaWriteNode::Function { .. } => 16,
        FormulaWriteNode::Range => 29,
        FormulaWriteNode::BeginThunk => 34,
        FormulaWriteNode::EndThunk => 35,
        FormulaWriteNode::CategoryReference(_) => 66,
    }
}

const fn write_node_field_count(node: &FormulaWriteNode<'_>) -> usize {
    match node {
        FormulaWriteNode::Number(_) => 4,
        FormulaWriteNode::Text(_) | FormulaWriteNode::Boolean(_) => 2,
        FormulaWriteNode::CellReference { .. } => 3,
        FormulaWriteNode::ResolvedCellReference { .. } => 3,
        FormulaWriteNode::ResolvedRange { .. }
        | FormulaWriteNode::WholeRows { .. }
        | FormulaWriteNode::WholeColumns { .. } => 3,
        FormulaWriteNode::Function { .. } => 3,
        FormulaWriteNode::CategoryReference(_) => 2,
        FormulaWriteNode::Binary(_)
        | FormulaWriteNode::Negation
        | FormulaWriteNode::Percent
        | FormulaWriteNode::BeginThunk
        | FormulaWriteNode::EndThunk
        | FormulaWriteNode::Range => 1,
    }
}

pub(super) fn encoded_write_node_len_in(
    node: &FormulaWriteNode<'_>,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<usize, DecodeError> {
    let base = varint_field_len(1, u64::from(write_node_kind(node)))?;
    match node {
        FormulaWriteNode::Number(value) => {
            let (low, high) = formula_decimal128_parts(*value)?;
            checked(
                checked(checked(base, 9)?, varint_field_len(42, low)?)?,
                varint_field_len(43, high)?,
            )
        },
        FormulaWriteNode::Text(text) => checked(base, length_delimited_field_len(6, text.len())?),
        FormulaWriteNode::Boolean(value) => checked(base, varint_field_len(5, u64::from(*value))?),
        FormulaWriteNode::CellReference { column, row } => {
            let column = encoded_axis_len(*column)?;
            let row = encoded_axis_len(*row)?;
            checked(
                checked(base, length_delimited_field_len(26, column)?)?,
                length_delimited_field_len(27, row)?,
            )
        },
        FormulaWriteNode::ResolvedCellReference { owner, reference } => {
            let target = resolved_target(context, owners, *owner)?;
            let column = lowered_axis(
                reference.column,
                context
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?
                    .host_column,
                reference.column_absolute,
            )?;
            let row = lowered_axis(
                reference.row,
                context
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?
                    .host_row,
                reference.row_absolute,
            )?;
            let mut length = checked(
                checked(
                    base,
                    length_delimited_field_len(26, encoded_axis_len(column)?)?,
                )?,
                length_delimited_field_len(27, encoded_axis_len(row)?)?,
            )?;
            if let Some(uid) = target.uid {
                length = checked(
                    length,
                    length_delimited_field_len(28, cross_extra_len(uid)?)?,
                )?;
            }
            Ok(length)
        },
        FormulaWriteNode::ResolvedRange { owner, start, end } => {
            colon_tract_node_len(base, *owner, *start, *end, false, context, owners)
        },
        FormulaWriteNode::WholeRows { owner, start, end } => {
            whole_axis_node_len(base, *owner, *start, *end, true, context, owners)
        },
        FormulaWriteNode::WholeColumns { owner, start, end } => {
            whole_axis_node_len(base, *owner, *start, *end, false, context, owners)
        },
        FormulaWriteNode::Function {
            identifier,
            argument_count,
        } => checked(
            checked(base, varint_field_len(2, u64::from(*identifier))?)?,
            varint_field_len(3, u64::from(*argument_count))?,
        ),
        FormulaWriteNode::CategoryReference(reference) => checked(
            base,
            length_delimited_field_len(
                39,
                length_delimited_field_len(1, category_archive_len(*reference)?)?,
            )?,
        ),
        FormulaWriteNode::Binary(_)
        | FormulaWriteNode::Negation
        | FormulaWriteNode::Percent
        | FormulaWriteNode::BeginThunk
        | FormulaWriteNode::EndThunk
        | FormulaWriteNode::Range => Ok(base),
    }
}

pub(super) fn encoded_axis_len(axis: FormulaWriteAxis) -> Result<usize, DecodeError> {
    checked(
        varint_field_len(1, u64::from(zigzag_encode_32(axis.coordinate)))?,
        varint_field_len(2, u64::from(axis.absolute))?,
    )
}

pub(super) fn varint_field_len(field: u32, value: u64) -> Result<usize, DecodeError> {
    checked(varint_len(u64::from(field) << 3), varint_len(value))
}

pub(super) fn length_delimited_field_len(
    field: u32,
    value_len: usize,
) -> Result<usize, DecodeError> {
    let value_len_u64 = u64::try_from(value_len).map_err(|_error| malformed())?;
    checked(
        checked(
            varint_len((u64::from(field) << 3) | 2),
            varint_len(value_len_u64),
        )?,
        value_len,
    )
}
