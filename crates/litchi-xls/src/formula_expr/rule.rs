//! What Excel accepts in the formula of a conditional format or validation.

use super::{EncodeContext, EncodeError, Encoded, Place, Root, encode_limited};
use litchi_sheet::formula::{BinaryOp, Expr, Target};

/// Encode the formula of a worksheet rule. Excel does not open a workbook
/// with a union or an intersection in a rule, with the value of a range
/// operator, or with a rule that tests a value and is an area alone. The
/// same area in parentheses opens, and has the effect it has in XLSX.
///
/// # Errors
///
/// As [`encode`](super::encode), and [`EncodeError::Reference`] for a union,
/// an intersection or the value of a range operator.
pub(crate) fn encode(
    expr: &Expr,
    root: Root,
    context: &mut dyn EncodeContext,
    origin: Option<(u32, u32)>,
) -> Result<Encoded, EncodeError> {
    let mut allowed = true;
    expr.walk(&mut |node| {
        allowed &= !matches!(
            node,
            Expr::Binary(BinaryOp::Union | BinaryOp::Intersect, ..)
        );
    });
    if !allowed {
        return Err(EncodeError::Reference);
    }
    let area = matches!(expr, Expr::Reference(reference)
        if matches!(reference.target, Target::Area(..) | Target::Rows(..) | Target::Columns(..)));
    let mut encoded = encode_limited(expr, root, context, Place::Rule(origin))?;
    if area && root == Root::Cell {
        encoded.rgce.push(0x15);
    }
    Ok(encoded)
}
