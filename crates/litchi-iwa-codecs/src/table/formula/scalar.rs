use super::{
    BinaryOperator, Budget, CellCoordinate, DecodeError, DecodeOptions, DecodeReport, Field,
    FormulaContext, FormulaNode, FormulaWriteContext, InvalidReason, LocalPrecedent, NodeFields,
    WriteTarget, decode_cross_uid, decode_resolved_colon, malformed, matches_formula_decimal,
    next_field, present, require, required, set_once, str, validate_context, zigzag32,
};
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;

pub(super) fn classify_node(
    kind: u32,
    fields: NodeFields<'_>,
    context: FormulaContext,
    budget: &mut Budget,
    depth: u32,
) -> Result<(FormulaNode, Option<LocalPrecedent>), DecodeError> {
    const FUNCTION: u16 = 1 << 0;
    const ARGUMENTS: u16 = 1 << 1;
    const NUMBER: u16 = 1 << 2;
    const BOOLEAN: u16 = 1 << 3;
    const TOKEN: u16 = 1 << 4;
    const LOCAL: u16 = 1 << 5;
    const COLUMN: u16 = 1 << 6;
    const ROW: u16 = 1 << 7;
    const TRACT: u16 = 1 << 8;
    const STICKY: u16 = 1 << 9;
    const COLON: u16 = 1 << 10;
    let cross_uid = fields
        .cross_extra
        .map(|cross| decode_cross_uid(cross, budget, budget.options))
        .transpose()?;
    let payload = present(fields.function.is_some(), FUNCTION)
        | present(fields.arguments.is_some(), ARGUMENTS)
        | present(fields.number.is_some(), NUMBER)
        | present(fields.boolean.is_some(), BOOLEAN)
        | present(fields.token.is_some(), TOKEN)
        | present(fields.local.is_some(), LOCAL)
        | present(fields.column.is_some(), COLUMN)
        | present(fields.row.is_some(), ROW)
        | present(fields.tract.is_some(), TRACT)
        | present(fields.sticky.is_some(), STICKY)
        | present(fields.colon.is_some(), COLON);
    let no_payload = || payload == 0;
    let binary = match kind {
        1 => Some(BinaryOperator::Add),
        2 => Some(BinaryOperator::Subtract),
        3 => Some(BinaryOperator::Multiply),
        4 => Some(BinaryOperator::Divide),
        5 => Some(BinaryOperator::Power),
        6 => Some(BinaryOperator::Concatenate),
        7 => Some(BinaryOperator::GreaterThan),
        8 => Some(BinaryOperator::GreaterThanOrEqual),
        9 => Some(BinaryOperator::LessThan),
        10 => Some(BinaryOperator::LessThanOrEqual),
        11 => Some(BinaryOperator::Equal),
        12 => Some(BinaryOperator::NotEqual),
        _ => None,
    };
    if let Some(operator) = binary {
        require(no_payload())?;
        return Ok((FormulaNode::Binary(operator), None));
    }
    let (node, coordinate) = match kind {
        13 if no_payload() => (FormulaNode::Negation, None),
        14 if no_payload() => (FormulaNode::PlusSign, None),
        15 if no_payload() => (FormulaNode::Percent, None),
        16 => (
            FormulaNode::Function {
                identifier: fields
                    .function
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
                argument_count: fields.arguments.unwrap_or(0),
            },
            None,
        ),
        17 => (
            FormulaNode::Number {
                bits: fields
                    .number
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
            },
            None,
        ),
        18 => (
            FormulaNode::Boolean(
                fields
                    .boolean
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
            ),
            None,
        ),
        22 if no_payload() => (FormulaNode::Empty, None),
        23 => (
            FormulaNode::Token(
                fields
                    .token
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
            ),
            None,
        ),
        27 => {
            let local = decode_local(
                fields
                    .local
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
                context,
                budget,
                depth,
            )?;
            (
                FormulaNode::LocalCell {
                    coordinate: local.0,
                    row_is_sticky: local.1,
                    column_is_sticky: local.2,
                },
                Some(local.0),
            )
        },
        29 if no_payload() => (FormulaNode::Colon, None),
        32 => (FormulaNode::AppendWhitespace, None),
        33 => (FormulaNode::PrependWhitespace, None),
        36 => {
            let row = decode_axis(
                fields
                    .row
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
                false,
                budget,
                depth,
            )?;
            let column = decode_axis(
                fields
                    .column
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?,
                true,
                budget,
                depth,
            )?;
            let coordinate = CellCoordinate {
                row: resolve(context.host_row, row.0, row.1)?,
                column: resolve(context.host_column, column.0, column.1)?,
            };
            if cross_uid.is_none() {
                validate_coordinate(coordinate, context)?;
            }
            (
                FormulaNode::LocalCellReference {
                    coordinate,
                    row_is_sticky: row.1,
                    column_is_sticky: column.1,
                },
                Some(coordinate),
            )
        },
        45 if fields.tract.is_none() => (FormulaNode::ColonWithUids, None),
        67 => {
            let sticky = fields
                .sticky
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
            let colon = fields
                .colon
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
            let target = WriteTarget {
                internal_owner: context.owner,
                uid: cross_uid,
                // A raw FormulaArchive has no owner geometry registry. Use
                // the bounded host geometry for this compatibility visitor;
                // the package-level owner graph remains authoritative for
                // dependency/evaluator decoding.
                rows: context.rows,
                columns: context.columns,
            };
            let write_context = FormulaWriteContext::new(
                context.owner,
                context.host_row,
                context.host_column,
                context.rows,
                context.columns,
            );
            let decoded = decode_resolved_colon(sticky, colon, write_context, target, budget)?;
            (
                FormulaNode::LocalRange {
                    top: decoded.top,
                    left: decoded.left,
                    bottom: decoded.bottom,
                    right: decoded.right,
                    begin_row_is_sticky: decoded.sticky[0],
                    begin_column_is_sticky: decoded.sticky[1],
                    end_row_is_sticky: decoded.sticky[2],
                    end_column_is_sticky: decoded.sticky[3],
                    whole_rows: decoded.whole_rows,
                    whole_columns: decoded.whole_columns,
                },
                Some(CellCoordinate {
                    row: decoded.top,
                    column: decoded.left,
                }),
            )
        },
        28 | 48 | 63..=66 | 68 => return Err(DecodeError::invalid(InvalidReason::ExternalOwner)),
        _ => return Err(DecodeError::invalid(InvalidReason::UnsupportedFormula)),
    };
    let allowed = match kind {
        16 => FUNCTION | ARGUMENTS,
        17 => NUMBER,
        18 => BOOLEAN,
        23 => TOKEN,
        27 => LOCAL,
        36 => COLUMN | ROW,
        45 => TRACT,
        67 => STICKY | COLON,
        _ => 0,
    };
    if fields.cross_extra.is_some() && !matches!(kind, 36 | 67) {
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    }
    require(payload & !allowed == 0)?;
    let precedent = coordinate.map(|coordinate| LocalPrecedent {
        owner: context.owner,
        coordinate,
        uid: cross_uid,
    });
    Ok((node, precedent))
}

fn decode_local(
    source: &[u8],
    context: FormulaContext,
    budget: &mut Budget,
    depth: u32,
) -> Result<(CellCoordinate, u32, u32), DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        let slot = &mut values[field.number as usize - 1];
        set_once(slot, field.varint_u32()?)?;
    }
    let coordinate = CellCoordinate {
        row: required(values[0])?,
        column: required(values[1])?,
    };
    let row_is_sticky = required(values[2])?;
    let column_is_sticky = required(values[3])?;
    validate_coordinate(coordinate, context)?;
    budget.message(source, depth)?;
    let view: projection::LocalCellReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_row_handle()
        || !view.has_column_handle()
        || !view.has_row_is_sticky()
        || !view.has_column_is_sticky()
        || view.row_handle != coordinate.row
        || view.column_handle != coordinate.column
        || view.row_is_sticky != row_is_sticky
        || view.column_is_sticky != column_is_sticky
    {
        return Err(DecodeError::invalid(InvalidReason::MissingRequired));
    }
    Ok((coordinate, row_is_sticky, column_is_sticky))
}

/// A literal stored in an individually delimited formula branch.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum BranchLiteral<'a> {
    Text(&'a str),
    Boolean(bool),
    Number(f64),
}

/// A table-local `IF(reference, yes, no)` with two same-kind literal arms.
/// Strings borrow the original AST, including any empty string.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct LiteralIf<'a> {
    pub condition: CellCoordinate,
    pub if_true: BranchLiteral<'a>,
    pub if_false: BranchLiteral<'a>,
}

/// Quick exclusion test for the exact final IF node accepted by
/// [`inspect_literal_if`]. A match says nothing about the rest of the AST.
#[must_use]
pub fn may_end_in_literal_if(source: &[u8]) -> bool {
    // Array field 1, six bytes, kind 16, function 62, three arguments.
    source.ends_with(&[0x0a, 6, 8, 16, 16, 62, 24, 3])
}

/// Recognize a simple conditional without evaluating either branch.
///
/// This narrow probe accepts an ordinary local reference followed by two
/// individually delimited literal thunks and the three-argument IF node.
/// A nonmatch does not validate the formula. Callers must still check the
/// entire formula and its dependencies before changing a stored result.
/// The report accounts for the probe even on a nonmatch.
pub fn inspect_literal_if(
    source: &[u8],
    context: FormulaContext,
    mut options: DecodeOptions,
) -> Result<(Option<LiteralIf<'_>>, DecodeReport), DecodeError> {
    validate_context(context)?;
    options.allow_opaque_unknown_fields = false;
    let mut budget = Budget::new(source, options)?;
    let parsed = match parse_literal_if(source, context, &mut budget) {
        Ok(value) => Some(value),
        Err(error) if error.invalid_reason().is_some() => None,
        Err(error) => return Err(error),
    };
    // Recognition here does not broaden the scalar evaluator's grammar.
    budget.unsupported_evaluator();
    Ok((parsed, budget.report()))
}

fn parse_literal_if<'a>(
    mut source: &'a [u8],
    context: FormulaContext,
    budget: &mut Budget,
) -> Result<LiteralIf<'a>, DecodeError> {
    fn field<'a>(
        input: &mut &'a [u8],
        tag: u32,
        depth: u32,
        budget: &mut Budget,
    ) -> Result<Field<'a>, DecodeError> {
        next_field(input, budget, depth)?
            .filter(|f| f.number == tag)
            .ok_or_else(malformed)
    }

    fn node<'a>(array: &mut &'a [u8], budget: &mut Budget) -> Result<(u32, &'a [u8]), DecodeError> {
        let mut data = field(array, 1, 2, budget)?.bytes()?;
        budget.node()?;
        budget.message(data, 3)?;
        let kind = field(&mut data, 1, 3, budget)?.varint_u32()?;
        Ok((kind, data))
    }

    fn branch<'a>(
        array: &mut &'a [u8],
        budget: &mut Budget,
    ) -> Result<BranchLiteral<'a>, DecodeError> {
        if !matches!(node(array, budget)?, (34, [])) {
            return Err(malformed());
        }
        let (kind, mut data) = node(array, budget)?;
        let literal = match kind {
            17 => {
                let value = f64::from_bits(field(&mut data, 4, 3, budget)?.fixed64()?);
                let low = field(&mut data, 42, 3, budget)?.varint()?;
                let high = field(&mut data, 43, 3, budget)?.varint()?;
                if !value.is_finite() || !matches_formula_decimal(value, low, high) {
                    return Err(malformed());
                }
                BranchLiteral::Number(value)
            },
            18 => BranchLiteral::Boolean(field(&mut data, 5, 3, budget)?.boolean()?),
            19 => {
                let text = field(&mut data, 6, 3, budget)?.bytes()?;
                budget.text(text.len())?;
                BranchLiteral::Text(str::from_utf8(text).map_err(|_| malformed())?)
            },
            _ => return Err(malformed()),
        };
        if !data.is_empty() || !matches!(node(array, budget)?, (35, [])) {
            return Err(malformed());
        }
        Ok(literal)
    }

    budget.message(source, 1)?;
    let mut array = field(&mut source, 1, 1, budget)?.bytes()?;
    if !source.is_empty() {
        return Err(malformed());
    }
    budget.message(array, 2)?;
    let (36, mut cell) = node(&mut array, budget)? else {
        return Err(malformed());
    };
    let column = field(&mut cell, 26, 3, budget)?.bytes()?;
    let row = field(&mut cell, 27, 3, budget)?.bytes()?;
    if !cell.is_empty() {
        return Err(malformed());
    }
    let (dx, abs_x) = decode_axis(column, true, budget, 4)?;
    let (dy, abs_y) = decode_axis(row, false, budget, 4)?;
    let column = resolve(context.host_column, dx, abs_x)?;
    let row = resolve(context.host_row, dy, abs_y)?;
    if row >= context.rows || column >= context.columns {
        return Err(malformed());
    }
    budget.precedent()?;
    let if_true = branch(&mut array, budget)?;
    let if_false = branch(&mut array, budget)?;
    if core::mem::discriminant(&if_true) != core::mem::discriminant(&if_false) {
        return Err(malformed());
    }
    let (16, mut function) = node(&mut array, budget)? else {
        return Err(malformed());
    };
    if field(&mut function, 2, 3, budget)?.varint_u32()? != 62
        || field(&mut function, 3, 3, budget)?.varint_u32()? != 3
        || !function.is_empty()
        || !array.is_empty()
    {
        return Err(malformed());
    }
    Ok(LiteralIf {
        condition: CellCoordinate { row, column },
        if_true,
        if_false,
    })
}

pub(super) fn decode_axis(
    source: &[u8],
    column: bool,
    budget: &mut Budget,
    depth: u32,
) -> Result<(i32, bool), DecodeError> {
    budget.message(source, depth)?;
    let mut coordinate = None;
    let mut absolute = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut coordinate, zigzag32(field.varint_u32()?))?,
            2 => set_once(&mut absolute, field.boolean()?)?,
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    let coordinate = required(coordinate)?;
    budget.message(source, depth)?;
    if column {
        let view: projection::ColumnCoordinateArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if !view.has_column() || view.column != coordinate || view.absolute != absolute {
            return Err(DecodeError::invalid(InvalidReason::MalformedWire));
        }
    } else {
        let view: projection::RowCoordinateArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if !view.has_row() || view.row != coordinate || view.absolute != absolute {
            return Err(DecodeError::invalid(InvalidReason::MalformedWire));
        }
    }
    Ok((coordinate, absolute.unwrap_or(false)))
}

pub(super) fn resolve(host: u32, coordinate: i32, absolute: bool) -> Result<u32, DecodeError> {
    let value = if absolute {
        i64::from(coordinate)
    } else {
        i64::from(host) + i64::from(coordinate)
    };
    u32::try_from(value).map_err(|_error| DecodeError::invalid(InvalidReason::InvalidCoordinate))
}

fn validate_coordinate(value: CellCoordinate, context: FormulaContext) -> Result<(), DecodeError> {
    if value.row >= context.rows || value.column >= context.columns {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    Ok(())
}
