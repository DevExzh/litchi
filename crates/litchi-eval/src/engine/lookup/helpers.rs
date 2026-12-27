use std::cmp::min;

use crate::parser::{Expr, RangeRef};
use litchi_core::sheet::{CellValue, Result};

use super::super::bin_op::arithmetic;
use super::super::criteria::{excel_pattern, text_equal, wildcard_match};
use super::super::{
    EvalCtx, FlatRange, ResolvedName, evaluate_expression, flatten_range_expr, to_number,
};

pub(super) enum ReferenceLookup {
    Point((u32, u32)),
    NameError(String),
    NotReference,
}

pub(super) fn first_cell_from_expr(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<ReferenceLookup> {
    let lookup = match expr {
        Expr::Reference { row, col, .. } => ReferenceLookup::Point((*row, *col)),
        Expr::Range(range) => ReferenceLookup::Point(range_first_cell(range)),
        Expr::Name(name) => match ctx.resolve_name(current_sheet, name.as_str())? {
            Some(ResolvedName::Cell { row, col, .. }) => ReferenceLookup::Point((row, col)),
            Some(ResolvedName::Range(range)) => ReferenceLookup::Point(range_first_cell(&range)),
            None => ReferenceLookup::NameError(format!("Unknown name: {}", name)),
        },
        _ => ReferenceLookup::NotReference,
    };

    Ok(lookup)
}

fn range_first_cell(range: &RangeRef) -> (u32, u32) {
    let row = min(range.start_row, range.end_row);
    let col = min(range.start_col, range.end_col);
    (row, col)
}

pub(super) fn is_1d(range: &FlatRange) -> bool {
    range.rows == 1 || range.cols == 1
}

/// An undefined name invalidates the array itself. A cell containing an
/// error is still part of a valid array and participates in its shape.
pub(super) fn flatten_lookup_array(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<Option<FlatRange>> {
    let resolved;
    let array = if let Expr::Name(name) = expr {
        resolved = match ctx.resolve_name(current_sheet, name)? {
            Some(ResolvedName::Cell { sheet, row, col }) => Expr::Reference { sheet, row, col },
            Some(ResolvedName::Range(range)) => Expr::Range(range),
            None => return Ok(None),
        };
        &resolved
    } else {
        expr
    };
    flatten_range_expr(ctx, current_sheet, array).map(Some)
}

pub(super) fn name_error() -> CellValue {
    CellValue::Error("#NAME?".into())
}

/// Legacy lookups coerce a blank search key to zero. A blank in the
/// searched range is still a gap. XMATCH and XLOOKUP keep blank keys.
pub(super) fn legacy_key(value: CellValue) -> CellValue {
    match value {
        CellValue::Empty => CellValue::Int(0),
        other => other,
    }
}

/// Decide once per lookup whether the key needs pattern matching.
pub(super) fn exact_matcher(key: &CellValue, wildcards: bool) -> impl Fn(&CellValue) -> bool {
    let pattern = match key {
        CellValue::String(s) if wildcards && s.contains(['*', '?', '~']) => Some(excel_pattern(s)),
        _ => None,
    };
    move |candidate| match pattern.as_deref() {
        Some(p) => matches!(candidate, CellValue::String(s) if wildcard_match(p, s)),
        None => values_equal(key, candidate),
    }
}

fn values_equal(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::String(x), CellValue::String(y)) => text_equal(x, y),
        (CellValue::Bool(x), CellValue::Bool(y)) => x == y,
        (CellValue::Empty, CellValue::Empty) => true,
        _ => matches!((to_number(a), to_number(b)), (Some(x), Some(y)) if x == y),
    }
}

/// `#N/A`, which every lookup function returns when it finds no match, so
/// that ISNA, IFNA and ERROR.TYPE recognise the miss.
pub(super) fn not_available() -> CellValue {
    CellValue::Error("#N/A".to_string())
}

/// `#VALUE!`, for an argument of the wrong kind or shape.
pub(super) fn value_error() -> CellValue {
    CellValue::Error("#VALUE!".to_string())
}

/// A match or search mode argument of MATCH, XLOOKUP or XMATCH.
pub(super) enum Mode {
    /// One of the values the function defines.
    Valid(i64),
    /// The value the function returns instead: an error the argument
    /// evaluated to, or `#VALUE!` for any value outside `valid`.
    Invalid(CellValue),
}

/// Evaluates a mode argument, or gives `default` when it is absent. The
/// value is coerced like an arithmetic operand (a blank cell is 0, a
/// boolean 1 or 0, numeric text a number) and a fraction is truncated.
pub(super) fn mode_argument(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: Option<&Expr>,
    default: i64,
    valid: &[i64],
) -> Result<Mode> {
    let Some(expr) = expr else {
        return Ok(Mode::Valid(default));
    };
    let mode = match evaluate_expression(ctx, current_sheet, expr)? {
        error @ CellValue::Error(_) => return Ok(Mode::Invalid(error)),
        value => match arithmetic(&value, ctx.is_1904_date_system())? {
            Some(n) if n.is_finite() => n.trunc() as i64,
            _ => return Ok(Mode::Invalid(value_error())),
        },
    };
    Ok(if valid.contains(&mode) {
        Mode::Valid(mode)
    } else {
        Mode::Invalid(value_error())
    })
}
