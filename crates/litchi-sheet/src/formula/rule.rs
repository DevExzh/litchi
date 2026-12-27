//! Excel formula restrictions for conditional formatting and data validation.
use super::{BinaryOp, Expr, Function, SheetScope, Target, functions, text};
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
                // The XLSB compiler also accepts a space before a call.
                Expr::Binary(BinaryOp::Intersect, left, right)
                    if restricted && !(format == FileFormat::Xlsb
                        && matches!(&**left, Expr::Name(name) if functions::biff12_by_name(&name.name.to_ascii_uppercase()).is_some())
                        && matches!(&**right, Expr::Paren(_))) => {
                    Some("Excel does not accept an intersection in this rule formula")
                },
                // Sheet2!A1:A5 is an area. A sheet qualifier after
                // the colon requires Excel to evaluate a range operator.
                Expr::Binary(BinaryOp::Range, first, last)
                    if (format == FileFormat::Xlsx || (format == FileFormat::Xlsb && restricted))
                        && (!(cell(first) && cell(last))
                            || (format == FileFormat::Xlsx
                                && matches!(&**last, Expr::Reference(r) if r.scope != SheetScope::Local))) =>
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
    let formula = formula.trim();
    let expr = text::parse(formula).ok()?;
    // A function name like LOG10 can also denote a cell. Excel reads
    // the intervening space in the stored XML as an intersection.
    if format == FileFormat::Xlsx
        && matches!(expr, Expr::Call(..))
        && formula
            .split_once('(')
            .is_some_and(|(head, _)| head.ends_with(' '))
    {
        return Some("write the function name immediately before its opening parenthesis");
    }
    refusal(format, &expr)
}

#[test]
fn xlsx_area_and_range_operator_have_different_sheet_qualifiers() {
    use litchi_core::FileFormat::Xlsx;
    for text in [
        "A1:Sheet2!A5",
        "Sheet2!A1:Sheet1!A5",
        "Sheet2!A1:Sheet2!A5",
        "SUM(Sheet2!A1:Sheet2!A5)>1",
        "'My Sheet'!A1:'My Sheet'!A5",
    ] {
        assert!(text_refusal(Xlsx, text).is_some(), "{text}");
    }
    for text in [
        "Sheet2!A1 : A5",
        "A1 : B1",
        "Sheet2!A1:A5",
        "SUM('My Sheet'!$A$1:$A$5)>1",
        "A1:B5",
        "COUNTIF(Sheet2!$A:$A,A1)>1",
    ] {
        assert_eq!(text_refusal(Xlsx, text), None, "{text}");
    }
}
