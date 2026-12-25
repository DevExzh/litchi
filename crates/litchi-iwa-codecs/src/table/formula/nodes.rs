use super::{
    Budget, CellCoordinate, DecodeError, FormulaContext, FormulaNode, FormulaVisitor,
    FormulaWriteRange, InvalidReason, LocalPrecedent, ReadResolution, UnsupportedLocal,
    classify_node, classify_resolved_node, malformed, matches_formula_decimal, next_field,
    parse_render_category, required, singular, strict_utf8, validate_unmodeled_field,
};
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum DecodeMode {
    Evaluator,
    Dependencies,
}

pub(super) fn decode_formula<V: FormulaVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    resolution: Option<&ReadResolution<'_>>,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    mode: DecodeMode,
) -> Result<(), DecodeError> {
    budget.message(source, 1)?;
    let mut ast = None;
    let mut host_column = None;
    let mut host_row = None;
    let mut column_negative = None;
    let mut row_negative = None;
    let mut opaque = [None; 4];
    let mut selected = [false; 9];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if !(1..=9).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut selected, field.number as usize - 1)?;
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
    budget.message(source, 1)?;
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
    decode_node_array(ast, context, resolution, budget, visitor, emit, mode, 2)
}

fn decode_node_array<V: FormulaVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    resolution: Option<&ReadResolution<'_>>,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    mode: DecodeMode,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let child = depth + 1;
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
        decode_node(
            field.bytes()?,
            context,
            resolution,
            budget,
            visitor,
            emit,
            mode,
            child,
        )?;
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct NodeFields<'source> {
    pub(super) kind: Option<u32>,
    pub(super) function: Option<u32>,
    pub(super) arguments: Option<u32>,
    pub(super) number: Option<u64>,
    pub(super) boolean: Option<bool>,
    pub(super) text: Option<&'source str>,
    pub(super) date: Option<u64>,
    pub(super) duration: Option<u64>,
    pub(super) token: Option<bool>,
    pub(super) array_num_col: Option<u32>,
    pub(super) array_num_row: Option<u32>,
    pub(super) list_num_args: Option<u32>,
    pub(super) thunk: Option<&'source [u8]>,
    pub(super) local: Option<&'source [u8]>,
    pub(super) cross: Option<&'source [u8]>,
    pub(super) unknown_function: Option<&'source str>,
    pub(super) unknown_function_args: Option<u32>,
    pub(super) column: Option<&'source [u8]>,
    pub(super) row: Option<&'source [u8]>,
    pub(super) cross_extra: Option<&'source [u8]>,
    pub(super) sticky: Option<&'source [u8]>,
    pub(super) colon: Option<&'source [u8]>,
    pub(super) decimal_low: Option<u64>,
    pub(super) decimal_high: Option<u64>,
    pub(super) uid: Option<&'source [u8]>,
    pub(super) tract: Option<&'source [u8]>,
    pub(super) category: Option<&'source [u8]>,
    pub(super) frozen_sticky: Option<&'source [u8]>,
    pub(super) category_levels: Option<&'source [u8]>,
    pub(super) lambda_idents: Option<&'source [u8]>,
    pub(super) whitespace: Option<&'source str>,
    unmodeled: bool,
    pub(super) present: u64,
}

pub(super) const fn is_schema_known_node_field(number: u32) -> bool {
    matches!(number, 1..=30 | 33..=47)
}

fn decode_node<V: FormulaVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    resolution: Option<&ReadResolution<'_>>,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
    mode: DecodeMode,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut fields = NodeFields::default();
    let mut seen = [false; 48];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 0 || field.number > 47 {
            if budget.options.allow_opaque_unknown_fields && field.number > 47 {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        if is_schema_known_node_field(field.number) {
            fields.present |= field_bit(field.number);
        }
        match field.number {
            1 => fields.kind = Some(field.varint_u32()?),
            2 => fields.function = Some(field.varint_u32()?),
            3 => fields.arguments = Some(field.varint_u32()?),
            4 => fields.number = Some(field.fixed64()?),
            5 => fields.boolean = Some(field.boolean()?),
            6 => {
                let text = strict_utf8(field.bytes()?)?;
                budget.text(text.len())?;
                fields.text = Some(text);
            },
            7 => {
                fields.date = Some(field.fixed64()?);
                fields.unmodeled = true;
            },
            8 => {
                fields.duration = Some(field.fixed64()?);
                fields.unmodeled = true;
            },
            10 => fields.token = Some(field.boolean()?),
            11 => {
                fields.array_num_col = Some(field.varint_u32()?);
                fields.unmodeled = true;
            },
            12 => {
                fields.array_num_row = Some(field.varint_u32()?);
                fields.unmodeled = true;
            },
            13 => {
                fields.list_num_args = Some(field.varint_u32()?);
                fields.unmodeled = true;
            },
            14 => {
                fields.thunk = Some(field.bytes()?);
                fields.unmodeled = true;
            },
            15 => fields.local = Some(field.bytes()?),
            16 => fields.cross = Some(field.bytes()?),
            17 => {
                let text = strict_utf8(field.bytes()?)?;
                budget.text(text.len())?;
                fields.unknown_function = Some(text);
                fields.unmodeled = true;
            },
            18 => {
                fields.unknown_function_args = Some(field.varint_u32()?);
                fields.unmodeled = true;
            },
            25 => {
                let text = strict_utf8(field.bytes()?)?;
                budget.text(text.len())?;
                fields.whitespace = Some(text);
            },
            26 => fields.column = Some(field.bytes()?),
            27 => fields.row = Some(field.bytes()?),
            28 => fields.cross_extra = Some(field.bytes()?),
            30 => fields.uid = Some(field.bytes()?),
            33 => fields.sticky = Some(field.bytes()?),
            38 => fields.tract = Some(field.bytes()?),
            39 => {
                fields.category = Some(field.bytes()?);
                fields.unmodeled = true;
            },
            40 => fields.colon = Some(field.bytes()?),
            41 => {
                fields.frozen_sticky = Some(field.bytes()?);
                fields.unmodeled = true;
            },
            44 => {
                fields.category_levels = Some(field.bytes()?);
                fields.unmodeled = true;
            },
            45 => {
                fields.lambda_idents = Some(field.bytes()?);
                fields.unmodeled = true;
            },
            42 => fields.decimal_low = Some(field.varint()?),
            43 => fields.decimal_high = Some(field.varint()?),
            // Fields 31 and 32 are not present in the current TSCE schema;
            // they are the only in-range gaps and therefore genuinely
            // unknown here.  Schema-known but evaluator-unmodeled fields
            // (date/duration/array/category/etc.) must still be validated and
            // marked unsupported rather than being silently ignored by the
            // compatibility mode.
            _ if budget.options.allow_opaque_unknown_fields
                && !is_schema_known_node_field(field.number) => {},
            _ => {
                validate_unmodeled_field(field, budget)?;
                fields.unmodeled = true;
            },
        }
    }
    let kind = fields
        .kind
        .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
    if resolution.is_some() && mode == DecodeMode::Dependencies && matches!(kind, 6 | 19) {
        budget.unsupported_evaluator();
    }
    budget.message(source, depth)?;
    let view: projection::ASTNodeArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_node_type()
        || u32::try_from(view.node_type).ok() != Some(kind)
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
        || view.sticky_bits != fields.sticky
        || view.colon_tract != fields.colon
        || view.decimal_low != fields.decimal_low
        || view.decimal_high != fields.decimal_high
        || view.uid_coordinate != fields.uid
        || view.tract_list != fields.tract
        || view.category_ref != fields.category
    {
        return Err(DecodeError::invalid(InvalidReason::MalformedWire));
    }
    // A resolved pivot-category reference: its precedents live in the
    // group-by model, not in the AST, so the dependency projection
    // tolerates it as an opaque operand and the formula is not evaluable.
    // The payload is still strictly validated.
    if kind == 66
        && resolution.is_some()
        && mode == DecodeMode::Dependencies
        && fields.present == field_bit(1) | field_bit(39)
    {
        parse_render_category(required(fields.category)?, budget, depth + 1)?;
        budget.unsupported_evaluator();
        return unsupported_local(kind, None, mode, budget, visitor, emit);
    }
    if fields.cross.is_some()
        || fields.uid.is_some()
        || matches!(kind, 28 | 48 | 63..=66 | 68)
        || (resolution.is_none() && fields.cross_extra.is_some() && !matches!(kind, 36 | 67))
    {
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    }
    // The writer emits a decimal128 sidecar alongside fixed64 numbers. A
    // matching sidecar is a valid scalar shape in both raw and resolved
    // archives; a mismatched raw sidecar is retained as an unsupported native
    // shape, while a resolved writer archive fails strict scalar validation.
    let decimal_shape_valid = match (fields.decimal_low, fields.decimal_high) {
        (None, None) => true,
        (Some(low), Some(high)) => fields
            .number
            .is_some_and(|bits| matches_formula_decimal(f64::from_bits(bits), low, high)),
        _ => false,
    };
    if resolution.is_none() {
        if !decimal_shape_valid {
            fields.unmodeled = true;
        }
    } else if !decimal_shape_valid {
        return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
    }
    if mode == DecodeMode::Evaluator && kind == 19 && fields.present == field_bit(1) | field_bit(6)
    {
        if emit {
            visitor.visit_text(required(fields.text)?)?;
        }
        return Ok(());
    }
    let unsupported_function = kind == 16
        && !budget.options.allow_unknown_functions
        && fields
            .function
            .is_some_and(|identifier| !matches!(identifier, 15 | 30 | 84 | 88 | 168));
    if resolution.is_some() && mode == DecodeMode::Dependencies && unsupported_function {
        budget.unsupported_evaluator();
    }
    let present = fields.present;
    if fields.unmodeled || (fields.tract.is_some() && kind != 45) || unsupported_function {
        if mode == DecodeMode::Dependencies
            && dependency_tolerates(kind, present, unsupported_function)
        {
            return unsupported_local(kind, fields.function, mode, budget, visitor, emit);
        }
        return Err(DecodeError::invalid(InvalidReason::UnsupportedFormula));
    }
    if let Some(resolution) = resolution {
        if let Some(node) =
            classify_resolved_node(kind, &fields, resolution, budget, depth + 1, visitor, emit)?
        {
            if emit {
                visitor.visit_node(node)?;
            }
            return Ok(());
        }
    }
    let (node, precedent) = match classify_node(kind, fields, context, budget, depth + 1) {
        Ok(value) => value,
        Err(error)
            if mode == DecodeMode::Dependencies
                && error.invalid_reason() == Some(InvalidReason::UnsupportedFormula) =>
        {
            if dependency_tolerates(kind, present, false) {
                return unsupported_local(kind, None, mode, budget, visitor, emit);
            }
            return Err(error);
        },
        Err(error) => return Err(error),
    };
    if emit {
        visitor.visit_node(node)?;
        if let FormulaNode::LocalRange {
            top,
            left,
            bottom,
            right,
            ..
        } = node
        {
            // A range already emits one precedent for every covered cell.
            // Carry the optional cross-owner UID on those facts so a raw
            // compatibility visitor can retain the prefix without emitting
            // a duplicate top-left precedent below.
            let range_uid = precedent.and_then(|value| value.uid);
            let range = FormulaWriteRange {
                internal_owner: context.owner,
                top,
                left,
                bottom,
                right,
            };
            let cells = usize::try_from(bottom - top + 1)
                .ok()
                .and_then(|rows| {
                    usize::try_from(right - left + 1)
                        .ok()
                        .and_then(|columns| rows.checked_mul(columns))
                })
                .ok_or_else(malformed)?;
            budget.work(cells.checked_add(1).ok_or_else(malformed)?)?;
            visitor.visit_range(range)?;
            for row in top..=bottom {
                for column in left..=right {
                    visitor.visit_precedent(LocalPrecedent {
                        owner: context.owner,
                        coordinate: CellCoordinate { row, column },
                        uid: range_uid,
                    })?;
                }
            }
        } else if let Some(precedent) = precedent {
            visitor.visit_precedent(precedent)?;
        }
    } else {
        if let FormulaNode::LocalRange {
            top,
            left,
            bottom,
            right,
            ..
        } = node
        {
            let cells = usize::try_from(bottom - top + 1)
                .ok()
                .and_then(|rows| {
                    usize::try_from(right - left + 1)
                        .ok()
                        .and_then(|columns| rows.checked_mul(columns))
                })
                .ok_or_else(malformed)?;
            budget.work(cells.checked_add(1).ok_or_else(malformed)?)?;
            budget.range()?;
            for _ in 0..cells {
                budget.precedent()?;
            }
        } else if precedent.is_some() {
            budget.precedent()?;
        }
    }
    Ok(())
}

pub(super) const fn field_bit(number: u32) -> u64 {
    1u64 << number
}

fn dependency_tolerates(kind: u32, present: u64, unsupported_function: bool) -> bool {
    let whitespace = field_bit(1) | field_bit(25);
    let allowed = match kind {
        16 if unsupported_function => whitespace | field_bit(2) | field_bit(3),
        6 | 30 | 34 | 35 | 54 | 56 | 57 | 69 | 70 => whitespace,
        19 => whitespace | field_bit(6),
        17 => whitespace | field_bit(4) | field_bit(42) | field_bit(43),
        20 => whitespace | field_bit(7) | field_bit(19) | field_bit(20) | field_bit(21),
        21 => {
            whitespace
                | field_bit(8)
                | field_bit(9)
                | field_bit(22)
                | field_bit(23)
                | field_bit(24)
                | field_bit(29)
        },
        24 => whitespace | field_bit(11) | field_bit(12),
        25 => whitespace | field_bit(13),
        31 => whitespace | field_bit(17) | field_bit(18),
        52 => whitespace | field_bit(34) | field_bit(35) | field_bit(36),
        53 => whitespace | field_bit(37),
        _ => return false,
    };
    present & !allowed == 0
}

fn unsupported_local<V: FormulaVisitor + ?Sized>(
    node_type: u32,
    function_identifier: Option<u32>,
    mode: DecodeMode,
    budget: &mut Budget,
    visitor: &mut V,
    emit: bool,
) -> Result<(), DecodeError> {
    if mode == DecodeMode::Evaluator {
        return Err(DecodeError::invalid(InvalidReason::UnsupportedFormula));
    }
    let unsupported = UnsupportedLocal {
        node_type,
        function_identifier,
    };
    if emit {
        visitor.visit_unsupported_local(unsupported)
    } else {
        budget.unsupported_local()
    }
}
