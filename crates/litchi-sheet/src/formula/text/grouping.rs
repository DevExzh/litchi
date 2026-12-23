//! Remove implicit grouping from BIFF formula text.

use super::{BinaryOp, Expr, PERCENT_PRECEDENCE, UNARY_PRECEDENCE};

/// Removes BIFF renderer grouping while retaining written parentheses
/// and those needed by the surrounding operator. A doubled pair contains
/// one written pair.
#[must_use]
pub fn clean_rendered(expr: Expr) -> Expr {
    // `bare_union` holds where a comma can only join references: a union
    // elsewhere stays grouped so its comma cannot separate arguments.
    fn clean(expr: Expr, minimum: u8, bare_union: bool) -> Expr {
        match expr {
            Expr::Paren(inner) => match *inner {
                Expr::Paren(written) => Expr::Paren(Box::new(clean(*written, 0, true))),
                Expr::Binary(op, ..)
                    if (op == BinaryOp::Union && !bare_union) || op.precedence() < minimum =>
                {
                    Expr::Paren(Box::new(clean(*inner, 0, true)))
                },
                Expr::Binary(..) | Expr::Reference(_) | Expr::Name(_) | Expr::Number(_) => {
                    clean(*inner, minimum, bare_union)
                },
                other => Expr::Paren(Box::new(clean(other, 0, true))),
            },
            Expr::Binary(operator, left, right) => {
                let precedence = operator.precedence();
                Expr::Binary(
                    operator,
                    Box::new(clean(
                        *left,
                        precedence,
                        bare_union && operator == BinaryOp::Union,
                    )),
                    Box::new(clean(*right, precedence + 1, false)),
                )
            },
            Expr::Unary(operator, operand) => {
                Expr::Unary(operator, Box::new(clean(*operand, UNARY_PRECEDENCE, false)))
            },
            Expr::Percent(operand) => {
                Expr::Percent(Box::new(clean(*operand, PERCENT_PRECEDENCE, false)))
            },
            Expr::Call(function, arguments) => Expr::Call(
                function,
                arguments
                    .into_iter()
                    .map(|arg| clean(arg, 0, false))
                    .collect(),
            ),
            other => other,
        }
    }
    clean(expr, 0, true)
}
