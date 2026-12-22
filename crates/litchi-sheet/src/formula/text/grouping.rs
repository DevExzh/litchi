//! Remove implicit grouping from BIFF formula text.

use super::{BinaryOp, Expr, PERCENT_PRECEDENCE, Reference, Target, UNARY_PRECEDENCE};

/// Removes BIFF renderer grouping while retaining written parentheses
/// and those needed by the surrounding operator. A doubled pair contains
/// one written pair.
#[must_use]
pub fn clean_rendered(expr: Expr) -> Expr {
    clean_grouping(expr, false)
}

/// Remove the grouping introduced by the BIFF8 binary operator renderer.
/// Parentheses around scalar operands are explicit PtgParen tokens.
#[must_use]
pub fn clean_rendered_xls(expr: Expr) -> Expr {
    clean_grouping(expr, true)
}

fn clean_grouping(expr: Expr, xls: bool) -> Expr {
    // `bare_union` holds where a comma can only join references: a union
    // elsewhere stays grouped so its comma cannot separate arguments.
    fn clean(expr: Expr, minimum: u8, bare_union: bool, xls: bool) -> Expr {
        match expr {
            Expr::Paren(inner) => match *inner {
                Expr::Paren(written) if !xls => {
                    Expr::Paren(Box::new(clean(*written, 0, true, xls)))
                },
                Expr::Binary(op, ..)
                    if (op == BinaryOp::Union && !bare_union)
                        || op.precedence() < minimum
                        || (xls && minimum == PERCENT_PRECEDENCE) =>
                {
                    Expr::Paren(Box::new(clean(*inner, 0, true, xls)))
                },
                // A rendered range operator parses as a single area. A
                // scalar in BIFF8 has no implicit grouping to discard.
                Expr::Reference(Reference {
                    target: Target::Area(..) | Target::Rows(..) | Target::Columns(..),
                    ..
                }) if minimum != PERCENT_PRECEDENCE => clean(*inner, minimum, bare_union, xls),
                Expr::Reference(_) | Expr::Name(_) | Expr::Number(_) if !xls => {
                    clean(*inner, minimum, bare_union, xls)
                },
                Expr::Binary(..) => clean(*inner, minimum, bare_union, xls),
                other => Expr::Paren(Box::new(clean(other, 0, true, xls))),
            },
            Expr::Binary(operator, left, right) => {
                let precedence = operator.precedence();
                Expr::Binary(
                    operator,
                    Box::new(clean(
                        *left,
                        precedence,
                        bare_union && operator == BinaryOp::Union,
                        xls,
                    )),
                    Box::new(clean(*right, precedence + 1, false, xls)),
                )
            },
            Expr::Unary(operator, operand) => Expr::Unary(
                operator,
                Box::new(clean(*operand, UNARY_PRECEDENCE, false, xls)),
            ),
            Expr::Percent(operand) => {
                Expr::Percent(Box::new(clean(*operand, PERCENT_PRECEDENCE, false, xls)))
            },
            Expr::Call(function, arguments) => Expr::Call(
                function,
                arguments
                    .into_iter()
                    .map(|arg| clean(arg, 0, false, xls))
                    .collect(),
            ),
            other => other,
        }
    }
    clean(expr, 0, true, xls)
}
