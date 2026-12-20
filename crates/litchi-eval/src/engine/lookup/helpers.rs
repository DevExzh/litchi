use std::cmp::min;

use crate::parser::{Expr, RangeRef};
use litchi_core::sheet::{CellValue, Result};

use super::super::bin_op::arithmetic;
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

pub(super) fn find_exact_match_index(
    lookup_val: &CellValue,
    values: &[CellValue],
) -> Option<usize> {
    for (idx, v) in values.iter().enumerate() {
        if values_equal(lookup_val, v) {
            return Some(idx);
        }
    }
    None
}

/// Fold case variants such as σ and ς without expanding ß into two letters.
fn fold_char(c: char) -> char {
    fn single(mut mapping: impl Iterator<Item = char>) -> Option<char> {
        let first = mapping.next()?;
        mapping.next().is_none().then_some(first)
    }

    single(c.to_uppercase())
        .and_then(|upper| single(upper.to_lowercase()))
        .unwrap_or(c)
}

pub(super) fn values_equal(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::String(x), CellValue::String(y)) => {
            if x.is_ascii() && y.is_ascii() {
                x.eq_ignore_ascii_case(y)
            } else {
                x.chars().map(fold_char).eq(y.chars().map(fold_char))
            }
        },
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

/// A `match_mode` or `search_mode` argument of XLOOKUP or XMATCH.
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
        value => match arithmetic(&value, ctx.is_1904_date_system()) {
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
