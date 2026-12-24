//! Remove implicit grouping from BIFF formula text.

use super::{BinaryOp, Expr, PERCENT_PRECEDENCE, UNARY_PRECEDENCE};

/// Removes BIFF renderer grouping while retaining written parentheses
/// and those needed by the surrounding operator. A doubled pair contains
/// one written pair.
#[must_use]
pub fn clean_rendered(mut expr: Expr) -> Expr {
    // Each node waits with the lowest precedence it can have without
    // parentheses, and `bare_union`, which holds where a comma can only join
    // references: a union elsewhere stays grouped so its comma cannot
    // separate arguments.
    let mut pending = vec![(&mut expr, 0, true)];
    while let Some((node, minimum, bare_union)) = pending.pop() {
        if let Expr::Paren(inner) = node {
            let doubled = matches!(**inner, Expr::Paren(_));
            let implicit = match &**inner {
                Expr::Binary(op, ..) => {
                    (*op != BinaryOp::Union || bare_union) && op.precedence() >= minimum
                },
                Expr::Reference(_) | Expr::Name(_) | Expr::Number(_) => true,
                _ => false,
            };
            if doubled || implicit {
                let inner = std::mem::replace(&mut **inner, Expr::Missing);
                *node = inner;
            }
            if implicit {
                pending.push((node, minimum, bare_union));
            } else if let Expr::Paren(written) = node {
                pending.push((written, 0, true));
            }
            continue;
        }
        match node {
            Expr::Binary(operator, left, right) => {
                let precedence = operator.precedence();
                pending.push((right, precedence + 1, false));
                let bare_union = bare_union && *operator == BinaryOp::Union;
                pending.push((left, precedence, bare_union));
            },
            Expr::Unary(_, operand) => pending.push((operand, UNARY_PRECEDENCE, false)),
            Expr::Percent(operand) => pending.push((operand, PERCENT_PRECEDENCE, false)),
            Expr::Call(_, arguments) => {
                pending.extend(arguments.iter_mut().map(|argument| (argument, 0, false)));
            },
            _ => {},
        }
    }
    expr
}
