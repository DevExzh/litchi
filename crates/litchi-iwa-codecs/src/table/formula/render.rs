use super::{
    BinaryOperator, Budget, DecodeError, DecodeLimit, FormulaContext,
    FormulaRenderCategoryReference, FormulaRenderCellReference, FormulaRenderColonTract,
    FormulaRenderCoordinatePair, FormulaRenderCrossTableCellReference, FormulaRenderEvent,
    FormulaRenderLocalCellReference, FormulaRenderVisitor, InvalidReason, NodeFields, field_bit,
    is_schema_known_node_field, malformed, next_field, parse_render_axis, parse_render_category,
    parse_render_colon, parse_render_cross_cell, parse_render_cross_extra, parse_render_local,
    parse_render_node_auxiliary, parse_render_sticky, parse_render_uuid, singular, strict_utf8,
    zigzag32,
};
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;

struct RenderPayloads {
    cell: FormulaRenderCellReference,
    local: Option<FormulaRenderLocalCellReference>,
    cross_table: Option<FormulaRenderCrossTableCellReference>,
    colon: Option<FormulaRenderColonTract>,
    category: Option<FormulaRenderCategoryReference>,
}

pub(super) fn decode_render_archive<V: FormulaRenderVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
) -> Result<(), DecodeError> {
    // The compatibility renderer accepts an empty FormulaArchive.
    if source.is_empty() {
        if emit {
            visitor.visit(FormulaRenderEvent::BeginArray { depth: 1 })?;
            visitor.visit(FormulaRenderEvent::EndArray)?;
        }
        return Ok(());
    }

    // Match the package wire preflight exactly: the root message is depth 0,
    // its AST array is depth 1, and each thunk adds an array/node pair.
    budget.message(source, 0)?;
    let mut ast = None;
    let mut host_column = None;
    let mut host_row = None;
    let mut column_negative = None;
    let mut row_negative = None;
    let mut opaque = [None; 4];
    let mut seen = [false; 9];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 0)? {
        if !(1..=9).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize - 1)?;
        match field.number {
            1 => ast = Some(field.bytes()?),
            2 => host_column = Some(field.varint_u32()?),
            3 => host_row = Some(field.varint_u32()?),
            4 => column_negative = Some(field.boolean()?),
            5 => row_negative = Some(field.boolean()?),
            6..=9 => opaque[field.number as usize - 6] = Some(field.bytes()?),
            _ => unreachable!(),
        }
    }
    let ast = ast.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
    let view: projection::FormulaArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_ast_node_array()
        || view.ast_node_array != ast
        || view.host_column != host_column
        || view.host_row != host_row
        || view.host_column_is_negative != column_negative
        || view.host_row_is_negative != row_negative
        || view.translation_flags != opaque[0]
        || view.host_table_uid != opaque[1]
        || view.host_column_uid != opaque[2]
        || view.host_row_uid != opaque[3]
    {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    parse_render_root_auxiliary(&opaque, budget, 1)?;
    decode_render_array(ast, context, budget, visitor, emit, 1)
}

fn parse_render_root_auxiliary(
    opaque: &[Option<&[u8]>; 4],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    if let Some(source) = opaque[0] {
        parse_render_translation_flags(source, budget, depth)?;
    }
    for source in opaque[1..].iter().flatten() {
        let _ = parse_render_uuid(source, budget, depth)?;
    }
    Ok(())
}

// Protobuf int32 values are encoded as the sign-extended uint64 representation
// for negative numbers.  Keep the same admission rule as the Numbers envelope
// preflight: values in the low u32 range and values in the sign-extended
// negative range are valid; the gap between them is not an int32.
pub(super) fn canonical_render_int32(value: u64) -> Result<i32, DecodeError> {
    if value <= i32::MAX as u64 || value >= 0xffff_ffff_8000_0000 {
        Ok(value as i32)
    } else {
        Err(malformed())
    }
}

pub(super) fn canonical_render_u32(value: u64) -> Result<u32, DecodeError> {
    u32::try_from(value).map_err(|_error| malformed())
}

pub(super) fn canonical_render_sint32(value: u64) -> Result<i32, DecodeError> {
    Ok(zigzag32(canonical_render_u32(value)?))
}

fn parse_render_translation_flags(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut seen = [false; 6];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=5).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        let _ = field.boolean()?;
    }
    Ok(())
}

fn decode_render_array<V: FormulaRenderVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    depth: u32,
) -> Result<(), DecodeError> {
    let logical_depth = budget.render_array_depth(depth)?;
    budget.message(source, depth)?;
    if emit {
        visitor.visit(FormulaRenderEvent::BeginArray {
            depth: logical_depth,
        })?;
    }
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 1 {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        if !emit {
            budget.node()?;
        }
        decode_render_node(field.bytes()?, context, budget, visitor, emit, depth + 1)?;
    }
    if emit {
        visitor.visit(FormulaRenderEvent::EndArray)?;
    }
    Ok(())
}

fn decode_render_node<V: FormulaRenderVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let fields = parse_render_node_fields(source, budget, depth)?;
    let kind = fields
        .kind
        .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
    let payloads = parse_render_payloads(&fields, kind, context, budget, emit, depth)?;
    let view: projection::ASTNodeArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_node_type()
        || view.node_type as u32 != kind
        || view.function_index != fields.function
        || view.function_num_args != fields.arguments
        || view.number.map(f64::to_bits) != fields.number
        || view.boolean != fields.boolean
        || view.string != fields.text
        || view.date.map(f64::to_bits) != fields.date
        || view.duration.map(f64::to_bits) != fields.duration
        || view.token_boolean != fields.token
        || view.array_num_col != fields.array_num_col
        || view.array_num_row != fields.array_num_row
        || view.list_num_args != fields.list_num_args
        || view.thunk_array != fields.thunk
        || view.local_cell_reference != fields.local
        || view.cross_table_cell_reference != fields.cross
        || view.unknown_function_string != fields.unknown_function
        || view.unknown_function_num_args != fields.unknown_function_args
        || view.whitespace != fields.whitespace
        || view.column != fields.column
        || view.row != fields.row
        || view.cross_table_extra != fields.cross_extra
        || view.uid_coordinate != fields.uid
        || view.sticky_bits != fields.sticky
        || view.tract_list != fields.tract
        || view.category_ref != fields.category
        || view.colon_tract != fields.colon
        || view.decimal_low != fields.decimal_low
        || view.decimal_high != fields.decimal_high
    {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }

    if !emit {
        return emit_render_node(
            kind, &fields, payloads, context, budget, visitor, false, depth,
        );
    }
    emit_render_node(
        kind, &fields, payloads, context, budget, visitor, true, depth,
    )
}

fn parse_render_node_fields<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<NodeFields<'source>, DecodeError> {
    let mut fields = NodeFields::default();
    let mut seen = [false; 48];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 0 || field.number > 47 {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        let schema_known = is_schema_known_node_field(field.number);
        if schema_known {
            singular(&mut seen, field.number as usize)?;
            fields.present |= field_bit(field.number);
        }
        match field.number {
            // `node_type` is a proto `int32`, not a `uint32`.  Buffa casts
            // sign-extended negative enum values back to `i32` and its enum
            // accessor then maps the unknown value to AdditionNode.  Retain
            // the low 32 bits here so that compatibility behavior is exact.
            1 => fields.kind = Some(canonical_render_int32(field.varint()?)? as u32),
            2 => fields.function = Some(field.varint_u32()?),
            3 => fields.arguments = Some(field.varint_u32()?),
            4 => fields.number = Some(field.fixed64()?),
            5 => fields.boolean = Some(field.boolean()?),
            6 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
                fields.text = Some(value);
            },
            7 => fields.date = Some(field.fixed64()?),
            8 => fields.duration = Some(field.fixed64()?),
            9 => {
                let _ = canonical_render_int32(field.varint()?)?;
            },
            10 => fields.token = Some(field.boolean()?),
            11 => fields.array_num_col = Some(field.varint_u32()?),
            12 => fields.array_num_row = Some(field.varint_u32()?),
            13 => fields.list_num_args = Some(field.varint_u32()?),
            14 => fields.thunk = Some(field.bytes()?),
            15 => fields.local = Some(field.bytes()?),
            16 => fields.cross = Some(field.bytes()?),
            17 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
                fields.unknown_function = Some(value);
            },
            18 => fields.unknown_function_args = Some(field.varint_u32()?),
            19 | 20 => {
                let _ = field.boolean()?;
            },
            21 | 34 | 35 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
            },
            22 | 23 | 24 | 37 | 46 => {
                let _ = canonical_render_u32(field.varint()?)?;
            },
            42 => fields.decimal_low = Some(field.varint()?),
            43 => fields.decimal_high = Some(field.varint()?),
            47 => {
                let _ = canonical_render_int32(field.varint()?)?;
            },
            25 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
                fields.whitespace = Some(value);
            },
            26 => fields.column = Some(field.bytes()?),
            27 => fields.row = Some(field.bytes()?),
            28 => fields.cross_extra = Some(field.bytes()?),
            29 => {
                let _ = field.boolean()?;
            },
            30 => fields.uid = Some(field.bytes()?),
            31 | 32 => {
                if !budget.options.allow_opaque_unknown_fields {
                    return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
                }
            },
            33 => fields.sticky = Some(field.bytes()?),
            36 => {
                let _ = field.boolean()?;
            },
            38 => fields.tract = Some(field.bytes()?),
            39 => fields.category = Some(field.bytes()?),
            40 => fields.colon = Some(field.bytes()?),
            41 => fields.frozen_sticky = Some(field.bytes()?),
            44 => fields.category_levels = Some(field.bytes()?),
            45 => fields.lambda_idents = Some(field.bytes()?),
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    Ok(fields)
}

fn parse_render_payloads<'source>(
    fields: &NodeFields<'source>,
    kind: u32,
    context: FormulaContext,
    budget: &mut Budget,
    emit: bool,
    depth: u32,
) -> Result<RenderPayloads, DecodeError> {
    let child_depth = depth.checked_add(1).ok_or_else(malformed)?;
    if kind != 26 {
        if let Some(thunk) = fields.thunk {
            // A thunk field on another node kind is ignored by the legacy
            // renderer, but its nested proto2 messages are still part of the
            // admitted archive. Scan them in both passes. The callback pass
            // emits only to the no-op visitor, so caller-visible events retain
            // the legacy node-kind semantics while aggregate accounting stays
            // exact.
            decode_render_array(thunk, context, budget, &mut (), emit, child_depth)?;
        }
    }
    parse_render_node_auxiliary(fields, budget, child_depth)?;
    let local = fields
        .local
        .map(|source| parse_render_local(source, budget, child_depth))
        .transpose()?;
    let cross_table = fields
        .cross
        .map(|source| parse_render_cross_cell(source, budget, child_depth))
        .transpose()?;
    let coordinates = match (fields.column, fields.row) {
        (Some(column), Some(row)) => Some(FormulaRenderCoordinatePair {
            column: parse_render_axis(column, true, budget, child_depth)?,
            row: parse_render_axis(row, false, budget, child_depth)?,
        }),
        (Some(column), None) => {
            let _ = parse_render_axis(column, true, budget, child_depth)?;
            None
        },
        (None, Some(row)) => {
            let _ = parse_render_axis(row, false, budget, child_depth)?;
            None
        },
        (None, None) => None,
    };
    let cross_table_extra = fields
        .cross_extra
        .map(|source| parse_render_cross_extra(source, budget, child_depth))
        .transpose()?;
    let sticky = fields
        .sticky
        .map(|source| parse_render_sticky(source, budget, child_depth))
        .transpose()?;
    let colon_summary = fields
        .colon
        .map(|source| parse_render_colon(source, budget, child_depth))
        .transpose()?;
    let colon = match kind {
        67 => Some(FormulaRenderColonTract {
            relative_column: colon_summary
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?
                .relative_column,
            relative_row: colon_summary
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?
                .relative_row,
            absolute_column: colon_summary
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?
                .absolute_column,
            absolute_row: colon_summary
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?
                .absolute_row,
            preserve_rectangular: colon_summary
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?
                .preserve_rectangular,
            sticky: sticky.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
            cross_table_extra,
        }),
        _ => None,
    };
    if kind == 24 {
        let columns = fields.array_num_col.unwrap_or(0);
        let rows = fields.array_num_row.unwrap_or(0);
        let count = columns.checked_mul(rows).ok_or_else(malformed)?;
        ensure_render_argument_count(count, budget)?;
    }
    if kind == 16 {
        ensure_render_argument_count(fields.arguments.unwrap_or(0), budget)?;
    }
    if kind == 25 {
        ensure_render_argument_count(fields.list_num_args.unwrap_or(0), budget)?;
    }
    if kind == 31 {
        ensure_render_argument_count(fields.unknown_function_args.unwrap_or(0), budget)?;
    }
    let category = fields
        .category
        .map(|source| parse_render_category(source, budget, child_depth))
        .transpose()?;
    Ok(RenderPayloads {
        cell: FormulaRenderCellReference {
            coordinates,
            local,
            cross_table,
            cross_table_extra,
        },
        local,
        cross_table,
        colon,
        category,
    })
}

fn ensure_render_argument_count(value: u32, budget: &Budget) -> Result<(), DecodeError> {
    let value = usize::try_from(value).map_err(|_error| malformed())?;
    if value > budget.options.max_nodes {
        return Err(DecodeError::limited(DecodeLimit::Nodes {
            observed: value,
            maximum: budget.options.max_nodes,
        }));
    }
    Ok(())
}

fn emit_render_node<V: FormulaRenderVisitor + ?Sized>(
    kind: u32,
    fields: &NodeFields<'_>,
    payloads: RenderPayloads,
    context: FormulaContext,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    depth: u32,
) -> Result<(), DecodeError> {
    if kind == 26 {
        let Some(thunk) = fields.thunk else {
            if emit {
                visitor.visit(FormulaRenderEvent::Ignored {
                    raw_node_type: kind,
                })?;
            }
            return Ok(());
        };
        if emit {
            visitor.visit(FormulaRenderEvent::ThunkBegin)?;
        }
        decode_render_array(thunk, context, budget, visitor, emit, depth + 1)?;
        if emit {
            visitor.visit(FormulaRenderEvent::ThunkEnd)?;
        }
        return Ok(());
    }
    if !emit {
        // The preflight pass still descends into every nested thunk.  Other
        // nested payloads were forced by `parse_render_payloads` above.
        return Ok(());
    }
    let event = match kind {
        1 => FormulaRenderEvent::Binary(BinaryOperator::Add),
        2 => FormulaRenderEvent::Binary(BinaryOperator::Subtract),
        3 => FormulaRenderEvent::Binary(BinaryOperator::Multiply),
        4 => FormulaRenderEvent::Binary(BinaryOperator::Divide),
        5 => FormulaRenderEvent::Binary(BinaryOperator::Power),
        6 => FormulaRenderEvent::Binary(BinaryOperator::Concatenate),
        7 => FormulaRenderEvent::Binary(BinaryOperator::GreaterThan),
        8 => FormulaRenderEvent::Binary(BinaryOperator::GreaterThanOrEqual),
        9 => FormulaRenderEvent::Binary(BinaryOperator::LessThan),
        10 => FormulaRenderEvent::Binary(BinaryOperator::LessThanOrEqual),
        11 => FormulaRenderEvent::Binary(BinaryOperator::Equal),
        12 => FormulaRenderEvent::Binary(BinaryOperator::NotEqual),
        13 => FormulaRenderEvent::Negation,
        14 => FormulaRenderEvent::PlusSign,
        15 => FormulaRenderEvent::Percent,
        16 => match fields.function {
            Some(identifier) => FormulaRenderEvent::Function {
                identifier,
                argument_count: fields.arguments.unwrap_or(0),
            },
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        17 => match fields.number {
            Some(bits) => FormulaRenderEvent::Number {
                value: f64::from_bits(bits),
            },
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        18 => match fields.boolean {
            Some(value) => FormulaRenderEvent::Boolean(value),
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        19 => match fields.text {
            Some(value) => FormulaRenderEvent::String(value),
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        20 => match fields.date {
            Some(bits) => FormulaRenderEvent::Date {
                value: f64::from_bits(bits),
            },
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        21 => match fields.duration {
            Some(bits) => FormulaRenderEvent::Duration {
                value: f64::from_bits(bits),
            },
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        22 => FormulaRenderEvent::EmptyArgument,
        23 => match fields.token {
            Some(value) => FormulaRenderEvent::Token(value),
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        24 => FormulaRenderEvent::Array {
            columns: fields.array_num_col.unwrap_or(0),
            rows: fields.array_num_row.unwrap_or(0),
        },
        25 => match fields.list_num_args {
            Some(argument_count) => FormulaRenderEvent::List { argument_count },
            None => FormulaRenderEvent::Ignored {
                raw_node_type: kind,
            },
        },
        27 => FormulaRenderEvent::LocalCellReference(payloads.local),
        28 => FormulaRenderEvent::CrossTableCellReference(payloads.cross_table),
        29 => FormulaRenderEvent::Colon,
        30 | 46 => FormulaRenderEvent::ReferenceError,
        31 => FormulaRenderEvent::UnknownFunction {
            name: fields.unknown_function,
            argument_count: fields.unknown_function_args.unwrap_or(0),
        },
        32 => FormulaRenderEvent::AppendWhitespace,
        33 => FormulaRenderEvent::PrependWhitespace,
        34 | 35 | 48 | 52..=57 | 63..=65 | 68..=70 => FormulaRenderEvent::Ignored {
            raw_node_type: kind,
        },
        36 => FormulaRenderEvent::CellReference(payloads.cell),
        45 => FormulaRenderEvent::ColonWithUids,
        66 => FormulaRenderEvent::CategoryReference(payloads.category),
        67 => FormulaRenderEvent::ColonTract(payloads.colon.ok_or_else(malformed)?),
        _ => {
            // The native enum accessor maps every unknown integer,
            // including zero, to the enum's default AdditionNode.
            FormulaRenderEvent::Binary(BinaryOperator::Add)
        },
    };
    visitor.visit(event)
}
