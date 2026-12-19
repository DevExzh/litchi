//! Whether an argument reaches a function as a reference or as a value.
//!
//! Aggregates such as SUM coerce numeric text and logical values supplied
//! directly but skip them in referenced cells. A function that returns a
//! reference, such as INDEX over a range or IF selecting a cell, passes a
//! reference, so the distinction follows the evaluated result rather than
//! the argument's syntax.

use litchi_core::sheet::{CellValue, Result};

use super::super::parser::Expr;
use super::{EvalCtx, evaluate_expression, for_each_value_in_expr};

/// The argument a selecting function evaluates, or the value it returns
/// without evaluating an argument.
pub(crate) enum Branch<'a> {
    Expr(&'a Expr),
    Value(CellValue),
}

impl Branch<'_> {
    pub(crate) fn evaluate(self, ctx: EvalCtx<'_>, current_sheet: &str) -> Result<CellValue> {
        match self {
            Branch::Expr(expr) => evaluate_expression(ctx, current_sheet, expr),
            Branch::Value(value) => Ok(value),
        }
    }
}

/// A reference written in the formula: a cell, a range or a defined name.
pub(crate) fn is_reference_syntax(expr: &Expr) -> bool {
    matches!(
        expr,
        Expr::Reference { .. } | Expr::Range(_) | Expr::Name(_)
    )
}

/// Evaluate a scalar argument and report whether its value came from a
/// reference. Selecting functions pass on the origin of the argument they
/// choose; INDEX and XLOOKUP return a reference when they index one, and
/// XLOOKUP without a match passes on its `if_not_found` argument.
pub(crate) fn evaluate_with_origin(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<(CellValue, bool)> {
    let Expr::FunctionCall { name, args } = expr else {
        let from_reference = is_reference_syntax(expr);
        return Ok((
            evaluate_expression(ctx, current_sheet, expr)?,
            from_reference,
        ));
    };
    let branch = match name.as_str() {
        "IF" => super::logical::if_branch(ctx, current_sheet, args)?,
        "IFS" => super::logical::ifs_branch(ctx, current_sheet, args)?,
        "SWITCH" => super::logical::switch_branch(ctx, current_sheet, args)?,
        "CHOOSE" => super::lookup::choose_branch(ctx, current_sheet, args)?,
        "INDEX" => {
            let from_reference = args.first().is_some_and(is_reference_syntax);
            return Ok((
                evaluate_expression(ctx, current_sheet, expr)?,
                from_reference,
            ));
        },
        "XLOOKUP" => match super::lookup::xlookup_branch(ctx, current_sheet, args)? {
            (Branch::Value(value), from_reference) => return Ok((value, from_reference)),
            (branch, _) => branch,
        },
        _ => return Ok((evaluate_expression(ctx, current_sheet, expr)?, false)),
    };
    match branch {
        Branch::Expr(chosen) => evaluate_with_origin(ctx, current_sheet, chosen),
        Branch::Value(value) => Ok((value, false)),
    }
}

/// Visit each value an aggregate argument supplies, with whether it came
/// from a reference. Ranges and defined names visit every cell they cover.
pub(crate) fn for_each_argument_value(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    arg: &Expr,
    mut visit: impl FnMut(&CellValue, bool) -> Result<()>,
) -> Result<()> {
    if matches!(arg, Expr::Range(_) | Expr::Name(_)) {
        return for_each_value_in_expr(ctx, current_sheet, arg, |value| visit(value, true));
    }
    let (value, from_reference) = evaluate_with_origin(ctx, current_sheet, arg)?;
    visit(&value, from_reference)
}
