//! Excel formula restrictions for conditional formatting and data validation.
use super::{BinaryOp, Expr, Function, Target, functions, text};
use litchi_core::FileFormat;

/// Why a rule containing this expression would be rejected on opening.
/// Cell formulas and defined names have different restrictions.
#[must_use]
pub fn refusal(format: FileFormat, expr: &Expr) -> Option<&'static str> {
    let mut root = expr;
    while let Expr::Paren(inner) = root {
        root = inner;
    }
    let mut reason = None;
    root.walk(&mut |node| {
        // Only a reference operator at the root of an XLSB formula
        // acquires the PtgMemFunc wrapper that Excel refuses in a rule.
        let restricted = format != FileFormat::Xlsb || std::ptr::eq(root, node);
        if reason.is_none() {
            reason = match node {
                Expr::Binary(BinaryOp::Union, ..) if restricted => {
                    Some("Excel does not accept a union in this rule formula")
                },
                Expr::Binary(BinaryOp::Intersect, ..) if restricted => {
                    Some("Excel does not accept an intersection in this rule formula")
                },
                Expr::Binary(BinaryOp::Range, first, last)
                    if format == FileFormat::Xlsx && !(cell(first) && cell(last)) =>
                {
                    Some("Excel does not accept this range operator in a rule formula")
                },
                Expr::Array(_) => {
                    Some("Excel does not accept an array constant in this rule formula")
                },
                Expr::Structured(_) if format == FileFormat::Xlsx => {
                    Some("Excel does not accept a structured reference in this rule formula")
                },
                Expr::Call(Function::Named(name), _)
                    if functions::biff8_by_name(name)
                        .is_some_and(functions::Biff8Function::macro_only) =>
                {
                    Some("Excel does not accept a macro function in a rule formula")
                },
                _ => None,
            };
        }
    });
    reason
}

fn cell(expr: &Expr) -> bool {
    matches!(expr, Expr::Reference(reference) if matches!(reference.target, Target::Cell(_)))
}

/// Check recognized Excel rule syntax, leaving other syntax to the format's
/// own formula parser. Simple references and numeric bounds need no tree.
#[must_use]
pub fn text_refusal(format: FileFormat, formula: &str) -> Option<&'static str> {
    if !formula.contains([',', ' ', '{', '(', '[', ':', '\t', '\n', '\r']) {
        return None;
    }
    refusal(format, &text::parse(formula.trim()).ok()?)
}
