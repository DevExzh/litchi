//! What Excel accepts in the formula of a conditional format or validation.

use super::{EncodeContext, EncodeError, Encoded, Root, encode_with_origin};
use litchi_sheet::formula::{BinaryOp, Expr, Target};

/// Encode the formula of a worksheet rule. Excel does not open a workbook
/// with a union or an intersection in a rule, or with a rule that tests a
/// value and is an area alone. The same area in parentheses opens, and each
/// cell compares its own value of the area.
///
/// # Errors
///
/// As [`encode_with_origin`], and [`EncodeError::Reference`] for a union or
/// an intersection.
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
    let mut encoded = encode_with_origin(expr, root, context, origin)?;
    if area && root == Root::Cell {
        encoded.rgce.push(0x15);
    }
    Ok(encoded)
}
