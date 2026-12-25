use super::{
    DecodeError, FormulaWriteAxis, FormulaWriteAxisReference, FormulaWriteCellReference,
    FormulaWriteContext, FormulaWriteDependencyVisitor, FormulaWriteNode, FormulaWritePrecedent,
    FormulaWriteRange, InvalidReason, ResolvedFormulaWriteOwner, WriteTarget, checked, malformed,
    resolved_target, validate_cell_endpoint,
};

pub(super) fn formula_dependency_counts(
    nodes: &[FormulaWriteNode<'_>],
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(usize, usize), DecodeError> {
    let mut precedents = 0usize;
    let mut ranges = 0usize;
    for node in nodes {
        let count = match node {
            FormulaWriteNode::ResolvedCellReference { .. } => 1,
            FormulaWriteNode::CategoryReference(_) => 2,
            FormulaWriteNode::ResolvedRange { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                let _internal_owner = target.internal_owner;
                validate_cell_endpoint(*start, target)?;
                validate_cell_endpoint(*end, target)?;
                ranges = checked(ranges, 1)?;
                rectangular_cell_count(*start, *end)?
            },
            FormulaWriteNode::WholeRows { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                let _internal_owner = target.internal_owner;
                ranges = checked(ranges, 1)?;
                axis_cell_count(*start, *end, target.columns)?
            },
            FormulaWriteNode::WholeColumns { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                let _internal_owner = target.internal_owner;
                ranges = checked(ranges, 1)?;
                axis_cell_count(*start, *end, target.rows)?
            },
            _ => 0,
        };
        precedents = checked(precedents, count)?;
    }
    Ok((precedents, ranges))
}

pub(super) fn emit_formula_dependencies(
    nodes: &[FormulaWriteNode<'_>],
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
    visitor: &mut dyn FormulaWriteDependencyVisitor,
) -> Result<(), DecodeError> {
    for node in nodes {
        match node {
            FormulaWriteNode::ResolvedCellReference { owner, reference } => {
                let target = resolved_target(context, owners, *owner)?;
                visitor.visit_precedent(FormulaWritePrecedent {
                    internal_owner: target.internal_owner,
                    row: reference.row,
                    column: reference.column,
                })?;
            },
            FormulaWriteNode::ResolvedRange { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                emit_rectangle(target, *start, *end, visitor)?;
            },
            FormulaWriteNode::WholeRows { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                let start_cell =
                    FormulaWriteCellReference::new(start.index, 0, start.absolute, false);
                let end_cell = FormulaWriteCellReference::new(
                    end.index,
                    target.columns - 1,
                    end.absolute,
                    false,
                );
                emit_rectangle(target, start_cell, end_cell, visitor)?;
            },
            FormulaWriteNode::WholeColumns { owner, start, end } => {
                let target = resolved_target(context, owners, *owner)?;
                let start_cell =
                    FormulaWriteCellReference::new(0, start.index, false, start.absolute);
                let end_cell =
                    FormulaWriteCellReference::new(target.rows - 1, end.index, false, end.absolute);
                emit_rectangle(target, start_cell, end_cell, visitor)?;
            },
            FormulaWriteNode::CategoryReference(reference) => {
                for (row, column) in [reference.grouping, reference.aggregate] {
                    visitor.visit_precedent(FormulaWritePrecedent {
                        internal_owner: reference.internal_owner,
                        row,
                        column,
                    })?;
                }
            },
            _ => {},
        }
    }
    Ok(())
}

fn emit_rectangle(
    target: WriteTarget,
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
    visitor: &mut dyn FormulaWriteDependencyVisitor,
) -> Result<(), DecodeError> {
    if start.row > end.row || start.column > end.column {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    visitor.visit_range(FormulaWriteRange {
        internal_owner: target.internal_owner,
        top: start.row,
        left: start.column,
        bottom: end.row,
        right: end.column,
    })?;
    for row in start.row..=end.row {
        for column in start.column..=end.column {
            visitor.visit_precedent(FormulaWritePrecedent {
                internal_owner: target.internal_owner,
                row,
                column,
            })?;
        }
    }
    Ok(())
}

fn rectangular_cell_count(
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
) -> Result<usize, DecodeError> {
    let rows = usize::try_from(start.row.abs_diff(end.row))
        .map_err(|_error| malformed())?
        .checked_add(1)
        .ok_or_else(malformed)?;
    let columns = usize::try_from(start.column.abs_diff(end.column))
        .map_err(|_error| malformed())?
        .checked_add(1)
        .ok_or_else(malformed)?;
    rows.checked_mul(columns).ok_or_else(malformed)
}

fn axis_cell_count(
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
    perpendicular: u32,
) -> Result<usize, DecodeError> {
    let selected = usize::try_from(start.index.abs_diff(end.index))
        .map_err(|_error| malformed())?
        .checked_add(1)
        .ok_or_else(malformed)?;
    selected
        .checked_mul(usize::try_from(perpendicular).map_err(|_error| malformed())?)
        .ok_or_else(malformed)
}

pub(super) fn lowered_axis(
    target: u32,
    host: u32,
    absolute: bool,
) -> Result<FormulaWriteAxis, DecodeError> {
    let coordinate = if absolute {
        i64::from(target)
    } else {
        i64::from(target) - i64::from(host)
    };
    Ok(FormulaWriteAxis::new(
        i32::try_from(coordinate)
            .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidCoordinate))?,
        absolute,
    ))
}
