use super::{
    Budget, CATEGORY_TRANSLATION_FLAGS, DecodeError, DecodeOptions, FormulaWriteAxis,
    FormulaWriteAxisReference, FormulaWriteCellReference, FormulaWriteContext, FormulaWriteNode,
    FormulaWriteOwnerUid, InvalidReason, ResolvedFormulaWriteOwner, canonical_render_int32,
    canonical_render_u32, category_payload, contains_category, formula_decimal128_parts,
    lowered_axis, malformed, next_field, required, resolved_target, set_once, strict_utf8,
    write_node_kind, zigzag32,
};
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;

pub(super) fn validate_canonical_formula_output(
    source: &[u8],
    nodes: &[FormulaWriteNode<'_>],
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let mut remaining = source;
    let root = next_field(&mut remaining, &mut budget, 1)?
        .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
    if root.number != 1 {
        return Err(malformed());
    }
    let ast = root.bytes()?;
    let expected_flags = contains_category(nodes).then_some(&CATEGORY_TRANSLATION_FLAGS[2..]);
    let flags = match next_field(&mut remaining, &mut budget, 1)? {
        None => None,
        Some(field) if field.number == 6 => Some(field.bytes()?),
        Some(_) => return Err(malformed()),
    };
    if !remaining.is_empty() || flags != expected_flags {
        return Err(malformed());
    }
    let view: projection::FormulaArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| malformed())?;
    if !view.has_ast_node_array()
        || view.ast_node_array != ast
        || view.host_column.is_some()
        || view.host_row.is_some()
        || view.host_column_is_negative.is_some()
        || view.host_row_is_negative.is_some()
        || view.translation_flags != expected_flags
        || view.host_table_uid.is_some()
        || view.host_column_uid.is_some()
        || view.host_row_uid.is_some()
    {
        return Err(malformed());
    }
    let mut remaining = ast;
    for expected in nodes {
        let field = next_field(&mut remaining, &mut budget, 2)?
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
        if field.number != 1 {
            return Err(malformed());
        }
        validate_canonical_write_node(
            field.bytes()?,
            expected,
            context,
            owners,
            &mut budget,
            options,
        )?;
    }
    if !remaining.is_empty() {
        return Err(malformed());
    }
    Ok(())
}

#[derive(Default)]
struct WrittenNodeFields<'source> {
    kind: Option<u32>,
    function: Option<u32>,
    arguments: Option<u32>,
    number: Option<u64>,
    boolean: Option<bool>,
    text: Option<&'source str>,
    column: Option<&'source [u8]>,
    row: Option<&'source [u8]>,
    cross_extra: Option<&'source [u8]>,
    sticky: Option<&'source [u8]>,
    colon: Option<&'source [u8]>,
    category: Option<&'source [u8]>,
    decimal_low: Option<u64>,
    decimal_high: Option<u64>,
}

pub(super) fn validate_canonical_write_node(
    source: &[u8],
    expected: &FormulaWriteNode<'_>,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut fields = WrittenNodeFields::default();
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 3)? {
        match field.number {
            1 => set_once(&mut fields.kind, field.varint_u32()?)?,
            2 => set_once(&mut fields.function, field.varint_u32()?)?,
            3 => set_once(&mut fields.arguments, field.varint_u32()?)?,
            4 => set_once(&mut fields.number, field.fixed64()?)?,
            5 => set_once(&mut fields.boolean, field.boolean()?)?,
            6 => set_once(&mut fields.text, strict_utf8(field.bytes()?)?)?,
            26 => set_once(&mut fields.column, field.bytes()?)?,
            27 => set_once(&mut fields.row, field.bytes()?)?,
            28 => set_once(&mut fields.cross_extra, field.bytes()?)?,
            33 => set_once(&mut fields.sticky, field.bytes()?)?,
            39 => set_once(&mut fields.category, field.bytes()?)?,
            40 => set_once(&mut fields.colon, field.bytes()?)?,
            42 => set_once(&mut fields.decimal_low, field.varint()?)?,
            43 => set_once(&mut fields.decimal_high, field.varint()?)?,
            _ => return Err(malformed()),
        }
    }
    if fields.kind != Some(write_node_kind(expected)) {
        return Err(malformed());
    }
    match expected {
        FormulaWriteNode::Number(value)
            if fields.number == Some(value.to_bits())
                && Some(formula_decimal128_parts(*value)?)
                    == fields.decimal_low.zip(fields.decimal_high) => {},
        FormulaWriteNode::Text(text) if fields.text == Some(*text) => {},
        FormulaWriteNode::Boolean(value) if fields.boolean == Some(*value) => {},
        FormulaWriteNode::CellReference { column, row } => {
            validate_written_axis(required(fields.column)?, *column, true, budget, options)?;
            validate_written_axis(required(fields.row)?, *row, false, budget, options)?;
        },
        FormulaWriteNode::ResolvedCellReference { owner, reference } => {
            let target = resolved_target(context, owners, *owner)?;
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            validate_written_axis(
                required(fields.column)?,
                lowered_axis(
                    reference.column,
                    context.host_column,
                    reference.column_absolute,
                )?,
                true,
                budget,
                options,
            )?;
            validate_written_axis(
                required(fields.row)?,
                lowered_axis(reference.row, context.host_row, reference.row_absolute)?,
                false,
                budget,
                options,
            )?;
            validate_cross_extra(fields.cross_extra, target.uid, budget, options)?;
        },
        FormulaWriteNode::ResolvedRange { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_cross_extra(fields.cross_extra, target.uid, budget, options)?;
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            validate_colon_shape(
                fields.sticky,
                required(fields.colon)?,
                *start,
                *end,
                context,
                budget,
                options,
            )?;
        },
        FormulaWriteNode::WholeRows { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_cross_extra(fields.cross_extra, target.uid, budget, options)?;
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            validate_whole_axis_shape(
                fields.sticky,
                required(fields.colon)?,
                *start,
                *end,
                true,
                context,
                budget,
                options,
            )?;
        },
        FormulaWriteNode::WholeColumns { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_cross_extra(fields.cross_extra, target.uid, budget, options)?;
            let context =
                context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            validate_whole_axis_shape(
                fields.sticky,
                required(fields.colon)?,
                *start,
                *end,
                false,
                context,
                budget,
                options,
            )?;
        },
        FormulaWriteNode::Function {
            identifier,
            argument_count,
        } if fields.function == Some(*identifier) && fields.arguments == Some(*argument_count) => {
        },
        FormulaWriteNode::CategoryReference(reference)
            if fields.category == Some(category_payload(*reference)?.as_bytes()) => {},
        FormulaWriteNode::Binary(_)
        | FormulaWriteNode::Negation
        | FormulaWriteNode::Percent
        | FormulaWriteNode::BeginThunk
        | FormulaWriteNode::EndThunk
        | FormulaWriteNode::Range => {},
        _ => return Err(malformed()),
    }
    let view: projection::ASTNodeArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| malformed())?;
    if !view.has_node_type()
        || u32::try_from(view.node_type).ok() != fields.kind
        || view.function_index != fields.function
        || view.function_num_args != fields.arguments
        || view.number.map(f64::to_bits) != fields.number
        || view.boolean != fields.boolean
        || view.string != fields.text
        || view.category_ref != fields.category
        || view.local_cell_reference.is_some()
        || view.cross_table_cell_reference.is_some()
        || view.column != fields.column
        || view.row != fields.row
        || view.cross_table_extra != fields.cross_extra
        || view.sticky_bits != fields.sticky
        || view.colon_tract != fields.colon
        || view.decimal_low != fields.decimal_low
        || view.decimal_high != fields.decimal_high
        || view.uid_coordinate.is_some()
        || view.tract_list.is_some()
    {
        return Err(malformed());
    }
    Ok(())
}

fn validate_written_axis(
    source: &[u8],
    expected: FormulaWriteAxis,
    column: bool,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut coordinate = None;
    let mut absolute = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        match field.number {
            1 => set_once(&mut coordinate, zigzag32(field.varint_u32()?))?,
            2 => set_once(&mut absolute, field.boolean()?)?,
            _ => return Err(malformed()),
        }
    }
    if coordinate != Some(expected.coordinate) || absolute != Some(expected.absolute) {
        return Err(malformed());
    }
    if column {
        let view: projection::ColumnCoordinateArchiveLazyView<'_> = options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| malformed())?;
        if !view.has_column()
            || view.column != expected.coordinate
            || view.absolute != Some(expected.absolute)
        {
            return Err(malformed());
        }
    } else {
        let view: projection::RowCoordinateArchiveLazyView<'_> = options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| malformed())?;
        if !view.has_row()
            || view.row != expected.coordinate
            || view.absolute != Some(expected.absolute)
        {
            return Err(malformed());
        }
    }
    Ok(())
}

pub(super) fn validate_cross_extra(
    source: Option<&[u8]>,
    expected: Option<FormulaWriteOwnerUid>,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    match (source, expected) {
        (None, None) => Ok(()),
        (Some(source), Some(expected)) => {
            budget.message(source, 4)?;
            let mut remaining = source;
            let mut table = None;
            while let Some(field) = next_field(&mut remaining, budget, 4)? {
                match field.number {
                    1 => set_once(&mut table, field.bytes()?)?,
                    _ if options.allow_opaque_unknown_fields => continue,
                    _ => return Err(malformed()),
                }
            }
            let uuid = table.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
            let mut words = [None; 4];
            let mut uuid_remaining = uuid;
            while let Some(field) = next_field(&mut uuid_remaining, budget, 5)? {
                if !(2..=5).contains(&field.number) {
                    if options.allow_opaque_unknown_fields {
                        continue;
                    }
                    return Err(malformed());
                }
                set_once(&mut words[field.number as usize - 2], field.varint_u32()?)?;
            }
            let expected_words = [
                expected.lower as u32,
                (expected.lower >> 32) as u32,
                expected.upper as u32,
                (expected.upper >> 32) as u32,
            ];
            if words != expected_words.map(Some) {
                return Err(malformed());
            }
            let extra: projection::CrossTableExtraArchiveLazyView<'_> = options
                .buffa()
                .decode_lazy_view(source)
                .map_err(|_error| malformed())?;
            let uuid_view: projection::CFUUIDArchiveLazyView<'_> = options
                .buffa()
                .decode_lazy_view(extra.table_id)
                .map_err(|_error| malformed())?;
            if !extra.has_table_id()
                || uuid_view.word0 != words[0]
                || uuid_view.word1 != words[1]
                || uuid_view.word2 != words[2]
                || uuid_view.word3 != words[3]
            {
                return Err(malformed());
            }
            Ok(())
        },
        _ => Err(malformed()),
    }
}

pub(super) fn validate_colon_shape(
    sticky: Option<&[u8]>,
    colon: &[u8],
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    context: FormulaWriteContext,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    validate_sticky(
        required(sticky)?,
        [
            start.row_absolute,
            start.column_absolute,
            end.row_absolute,
            end.column_absolute,
        ],
        budget,
        options,
    )?;
    validate_colon_bytes(colon, Some((start, end, context)), None, budget, options)
}

pub(super) fn validate_whole_axis_shape(
    sticky: Option<&[u8]>,
    colon: &[u8],
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    rows: bool,
    context: FormulaWriteContext,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let bits = if rows {
        [start.absolute, false, end.absolute, false]
    } else {
        [false, start.absolute, false, end.absolute]
    };
    validate_sticky(required(sticky)?, bits, budget, options)?;
    validate_colon_bytes(
        colon,
        None,
        Some((start, end, rows, context)),
        budget,
        options,
    )
}

pub(super) fn validate_sticky(
    source: &[u8],
    expected: [bool; 4],
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    budget.message(source, 4)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        if !(1..=4).contains(&field.number) {
            if options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        set_once(&mut values[field.number as usize - 1], field.boolean()?)?;
    }
    if values != expected.map(Some) {
        return Err(malformed());
    }
    let view: projection::StickyBitsArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| malformed())?;
    if !view.has_begin_row_absolute()
        || !view.has_begin_column_absolute()
        || !view.has_end_row_absolute()
        || !view.has_end_column_absolute()
        || view.begin_row_absolute != expected[0]
        || view.begin_column_absolute != expected[1]
        || view.end_row_absolute != expected[2]
        || view.end_column_absolute != expected[3]
    {
        return Err(malformed());
    }
    Ok(())
}

fn validate_colon_bytes(
    source: &[u8],
    rectangle: Option<(
        FormulaWriteCellReference,
        FormulaWriteCellReference,
        FormulaWriteContext,
    )>,
    axis: Option<(
        FormulaWriteAxisReference,
        FormulaWriteAxisReference,
        bool,
        FormulaWriteContext,
    )>,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    const EMPTY_RANGE_FIELD: (u32, (i64, Option<i64>)) = (0, (0, None));
    const MAX_RANGE_FIELDS: usize = 5;

    budget.message(source, 4)?;
    let mut remaining = source;
    let mut seen = [EMPTY_RANGE_FIELD; MAX_RANGE_FIELDS];
    let mut seen_len = 0usize;
    let mut preserve_seen = false;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        if !matches!(field.number, 1..=5) {
            if options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        let value = match field.number {
            1..=4 => {
                let bytes = field.bytes()?;
                budget.message(bytes, 5)?;
                let pair = decode_range_pair(bytes, field.number <= 2, budget)?;
                if field.number <= 2 {
                    let view: projection::RelativeRangeArchiveLazyView<'_> = options
                        .buffa()
                        .decode_lazy_view(bytes)
                        .map_err(|_error| malformed())?;
                    if !view.has_begin()
                        || i64::from(view.begin) != pair.0
                        || view.end.map(i64::from) != pair.1
                    {
                        return Err(malformed());
                    }
                } else {
                    let view: projection::AbsoluteRangeArchiveLazyView<'_> = options
                        .buffa()
                        .decode_lazy_view(bytes)
                        .map_err(|_error| malformed())?;
                    if !view.has_begin()
                        || i64::from(view.begin) != pair.0
                        || view.end.map(i64::from) != pair.1
                    {
                        return Err(malformed());
                    }
                }
                (field.number, pair)
            },
            5 => {
                if !field.boolean()? {
                    return Err(malformed());
                }
                if preserve_seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                preserve_seen = true;
                (5, (0, None))
            },
            _ => return Err(malformed()),
        };
        if value.0 != 5 {
            push_range_field(&mut seen, &mut seen_len, value)?;
        }
    }
    let mut expected = [EMPTY_RANGE_FIELD; MAX_RANGE_FIELDS];
    let mut expected_len = 0usize;
    if let Some((start, end, context)) = rectangle {
        append_expected_axis(
            &mut expected,
            &mut expected_len,
            start.column,
            end.column,
            start.column_absolute,
            end.column_absolute,
            context.host_column,
            1,
            3,
        )?;
        append_expected_axis(
            &mut expected,
            &mut expected_len,
            start.row,
            end.row,
            start.row_absolute,
            end.row_absolute,
            context.host_row,
            2,
            4,
        )?;
    } else if let Some((start, end, rows, context)) = axis {
        let (host, relative, absolute, sentinel_field, sentinel) = if rows {
            (context.host_row, 2, 4, 3, i16::MAX as u32)
        } else {
            (context.host_column, 1, 3, 4, i32::MAX as u32)
        };
        append_expected_axis(
            &mut expected,
            &mut expected_len,
            start.index,
            end.index,
            start.absolute,
            end.absolute,
            host,
            relative,
            absolute,
        )?;
        push_range_field(
            &mut expected,
            &mut expected_len,
            (sentinel_field, (i64::from(sentinel), None)),
        )?;
    }
    if seen_len != expected_len || seen[..seen_len] != expected[..expected_len] {
        return Err(malformed());
    }
    Ok(())
}

fn push_range_field(
    output: &mut [(u32, (i64, Option<i64>)); 5],
    length: &mut usize,
    value: (u32, (i64, Option<i64>)),
) -> Result<(), DecodeError> {
    let slot = output.get_mut(*length).ok_or_else(malformed)?;
    *slot = value;
    *length = length.checked_add(1).ok_or_else(malformed)?;
    Ok(())
}

pub(super) fn decode_range_pair(
    source: &[u8],
    relative: bool,
    budget: &mut Budget,
) -> Result<(i64, Option<i64>), DecodeError> {
    let mut begin = None;
    let mut end = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 5)? {
        if !matches!(field.number, 1 | 2) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        let value = if relative {
            i64::from(canonical_render_int32(field.varint()?)?)
        } else {
            i64::from(canonical_render_u32(field.varint()?)?)
        };
        match field.number {
            1 => set_once(&mut begin, value)?,
            2 => set_once(&mut end, value)?,
            _ => return Err(malformed()),
        }
    }
    Ok((required(begin)?, end))
}

fn append_expected_axis(
    output: &mut [(u32, (i64, Option<i64>)); 5],
    length: &mut usize,
    start: u32,
    end: u32,
    start_absolute: bool,
    end_absolute: bool,
    host: u32,
    relative_field: u32,
    absolute_field: u32,
) -> Result<(), DecodeError> {
    match (start_absolute, end_absolute) {
        (false, false) => push_range_field(
            output,
            length,
            (
                relative_field,
                (
                    i64::from(lowered_axis(start, host, false)?.coordinate),
                    (end != start)
                        .then(|| lowered_axis(end, host, false))
                        .transpose()?
                        .map(|v| i64::from(v.coordinate)),
                ),
            ),
        )?,
        (true, true) => push_range_field(
            output,
            length,
            (
                absolute_field,
                (i64::from(start), (end != start).then_some(i64::from(end))),
            ),
        )?,
        (false, true) => {
            push_range_field(
                output,
                length,
                (
                    relative_field,
                    (
                        i64::from(lowered_axis(start, host, false)?.coordinate),
                        None,
                    ),
                ),
            )?;
            push_range_field(output, length, (absolute_field, (i64::from(end), None)))?;
        },
        (true, false) => {
            push_range_field(
                output,
                length,
                (
                    relative_field,
                    (i64::from(lowered_axis(end, host, false)?.coordinate), None),
                ),
            )?;
            push_range_field(output, length, (absolute_field, (i64::from(start), None)))?;
        },
    }
    Ok(())
}
