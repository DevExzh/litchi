//! Excel formula restrictions for conditional formatting and data validation.
use super::{BinaryOp, Expr, Function, SheetScope, Target, functions, text};
use litchi_core::FileFormat;

/// Why a rule containing this expression would be rejected on opening.
/// Cell formulas and defined names have different restrictions.
#[must_use]
pub fn refusal(format: FileFormat, expr: &Expr) -> Option<&'static str> {
    diagnose_expr(format, expr, None).map(|(reason, _)| reason)
}

const R1C1: (&str, &str) = (
    "Excel does not accept an R1C1 reference in an A1 rule formula",
    "Write the reference in A1 notation.",
);

fn diagnose_expr(
    format: FileFormat,
    expr: &Expr,
    external_books: Option<usize>,
) -> Option<(&'static str, &'static str)> {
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
                    Some(("Excel does not accept a union in this rule formula", "Use separate arguments such as SUM(A1,B1) or a defined name."))
                },
                // The XLSB compiler also accepts a space before a call.
                Expr::Binary(BinaryOp::Intersect, left, right)
                    if restricted && !(format == FileFormat::Xlsb
                        && matches!(&**left, Expr::Name(name) if functions::biff12_by_name(&name.name.to_ascii_uppercase()).is_some())
                        && matches!(&**right, Expr::Paren(_))) => {
                    Some(("Excel does not accept an intersection in this rule formula", "Refer to the overlapping cells directly or use a defined name."))
                },
                // Sheet2!A1:A5 is an area. A sheet qualifier after
                // the colon requires Excel to evaluate a range operator.
                Expr::Binary(BinaryOp::Range, first, last)
                    if (format == FileFormat::Xlsx || (format == FileFormat::Xlsb && restricted))
                        && (!(cell(first) && cell(last))
                            || (format == FileFormat::Xlsx
                                && matches!(&**last, Expr::Reference(r) if r.scope != SheetScope::Local))) =>
                {
                    Some(("Excel does not accept this range operator in a rule formula", "Use a simple area such as Sheet2!A1:A5 or a defined name."))
                },
                Expr::Array(_) => {
                    Some(("Excel does not accept an array constant in this rule formula", "Put the values in cells and refer to the range."))
                },
                _ if external_books.is_some_and(|n| missing_link(node, n)) => {
                    Some(("The rule refers to a missing external workbook link", "Use an existing workbook link or a local reference."))
                },
                Expr::Name(name) if format == FileFormat::Xlsx && r1c1(&name.name) => {
                    Some(R1C1)
                },
                Expr::Structured(_) if format == FileFormat::Xlsx => {
                    Some(("Excel does not accept a structured reference in this rule formula", "Refer to the cells directly or use a defined name."))
                },
                Expr::Call(Function::Named(name), _)
                    if functions::biff8_by_name(name)
                        .is_some_and(functions::Biff8Function::macro_only) =>
                {
                    Some(("Excel does not accept a macro function in a rule formula", "Use a worksheet function or refer to a cell."))
                },
                _ => None,
            };
        }
    });
    reason
}

fn missing_link(node: &Expr, count: usize) -> bool {
    let scope = match node {
        Expr::Reference(r) => &r.scope,
        Expr::Name(n) | Expr::Call(Function::Custom(n), _) => &n.scope,
        _ => return false,
    };
    matches!(scope, SheetScope::External { book, .. } if *book == 0 || *book as usize > count)
}

fn cell(expr: &Expr) -> bool {
    matches!(expr, Expr::Reference(reference) if matches!(reference.target, Target::Cell(_)))
}

// Test only parsed names. RC1, R1 and C1 are valid A1-style cells.
fn r1c1(name: &str) -> bool {
    if matches!(name, "R" | "r" | "C" | "c") {
        return true;
    }
    let Some(rest) = name.strip_prefix(['R', 'r']) else {
        return false;
    };
    let Some((row, column)) = rest.split_once(['C', 'c']) else {
        return false;
    };
    let component = |part: &str, max: u32| {
        part.is_empty()
            || part
                .parse::<u32>()
                .is_ok_and(|n| (1..=max + 1).contains(&n))
    };
    component(row, super::MAX_ROW) && component(column, super::MAX_COLUMN)
}

/// Check recognized Excel rule syntax, leaving other syntax to the format's
/// own formula parser. Simple references and numeric bounds need no tree.
#[must_use]
pub fn text_refusal(format: FileFormat, formula: &str) -> Option<&'static str> {
    diagnose(format, formula, None).map(|(reason, _)| reason)
}

/// The reason Excel rejects a rule operand and a suggested correction.
/// Supply the number of external workbook links when the destination
/// workbook is available to resolve a one-based link index.
#[must_use]
pub fn diagnose(
    format: FileFormat,
    formula: &str,
    external_books: Option<usize>,
) -> Option<(&'static str, &'static str)> {
    let maybe_r1c1 = format == FileFormat::Xlsx && formula.contains(['r', 'R', 'c', 'C']);
    if !(maybe_r1c1 || formula.contains([',', ' ', '{', '(', '[', ':', '\t', '\n', '\r'])) {
        return None;
    }
    let formula = formula.trim();
    if format != FileFormat::Xlsb && spaced_call(formula) {
        return Some((
            "Excel does not accept a space before the opening parenthesis of a function",
            "Remove the space, for example AND(A1>1).",
        ));
    }
    if format == FileFormat::Xlsx && relative_r1c1(formula) {
        return Some(R1C1);
    }
    let expr = text::parse(formula).ok()?;
    diagnose_expr(format, &expr, external_books)
}

// Check before parsing. R[1]C[1] has no A1 syntax, and RC[-1] parses as a
// column of a table. No table can have one of these names.
fn relative_r1c1(text: &str) -> bool {
    let (mut quote, mut depth) = (None, 0_usize);
    for (i, c) in text.char_indices() {
        if Some(c) == quote {
            quote = None;
            continue;
        }
        match c {
            _ if quote.is_some() => {},
            '"' | '\'' => quote = Some(c),
            '[' => {
                let name = text[..i]
                    .rsplit(|c: char| !c.is_alphanumeric() && !matches!(c, '_' | '.' | '\\' | '?'))
                    .next()
                    .unwrap_or_default();
                if depth == 0
                    && r1c1(name)
                    && let Some((offset, _)) = text[i + 1..].split_once(']')
                    && offset.trim().parse::<i32>().is_ok()
                {
                    return true;
                }
                depth += 1;
            },
            ']' => depth = depth.saturating_sub(1),
            _ => {},
        }
    }
    false
}

// Check before parsing. LOG10 can look like a cell, while AND followed
// by a space parses as the intersection of a name and a group.
fn spaced_call(text: &str) -> bool {
    if !text.contains(" (") {
        return false;
    }
    let mut quote = None;
    for (i, c) in text.char_indices() {
        if Some(c) == quote {
            quote = None;
        } else if quote.is_none() {
            if matches!(c, '"' | '\'') {
                quote = Some(c);
            } else if c == '(' && text[..i].ends_with(' ') {
                let name = text[..i]
                    .trim_end()
                    .rsplit(|c: char| !c.is_alphanumeric() && !matches!(c, '_' | '.' | '$' | '?'))
                    .next()
                    .unwrap_or_default();
                if functions::biff12_by_name(&name.to_ascii_uppercase()).is_some() {
                    return true;
                }
            }
        }
    }
    false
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

#[test]
fn spaced_calls_are_distinct_from_intersections() {
    for formula in [
        "TRUE ()",
        "AND (A1>1)",
        "AND(LOG10 (A1)>1)",
        "SUM (A1:B2)>1",
    ] {
        let reason = text_refusal(FileFormat::Xlsx, formula).unwrap();
        assert!(
            reason.contains("space") && !reason.contains("intersection"),
            "{formula}: {reason}"
        );
    }
    for formula in [
        "AND( A1 > 1 )",
        "A1>1\t",
        r#"A1="AND (A1>1)""#,
        "'SUM (x)'!A1",
    ] {
        assert_eq!(text_refusal(FileFormat::Xlsx, formula), None, "{formula}");
    }
    assert!(
        text_refusal(FileFormat::Xlsx, "A1:B3 (A2:C3)")
            .unwrap()
            .contains("intersection")
    );
}

#[test]
fn rule_names_cannot_be_r1c1_references() {
    for formula in ["R1C1>1", "RC>1", "SUM(R2C3)", "rc", "R", "C"] {
        assert!(
            text_refusal(FileFormat::Xlsx, formula).is_some(),
            "{formula}"
        );
    }
    for formula in [
        "R[1]C[1]>1",
        "R[-1]C>1",
        "R[1]C>1",
        "SUM(R[-2]C:R[-1]C)>1",
        "Sheet2!R[1]C[1]>1",
        "RC[-1]",
        "R2C[1]",
        "r[1]",
        "C[1]",
        "$A$1+R[+2]C3",
    ] {
        let reason = text_refusal(FileFormat::Xlsx, formula);
        assert!(
            reason.is_some_and(|r| r.contains("R1C1")),
            "{formula}: {reason:?}"
        );
    }
    // Each bracket is looked at once.
    assert!(!relative_r1c1(&"[".repeat(1_000_000)));
    for formula in [
        "[1]Sheet1!A1",
        "[Book2.xlsx]Sheet1!A1>1",
        "'C[1]'!A1",
        r#"A1="R[1]C[1]""#,
        "R1>1",
        "C1",
        "RC1",
        "R1048577C1>1",
        "R0C3>1",
        "RCost",
        r#"A1="R1C1""#,
        "'RC'!A1",
        "RC!A1",
    ] {
        assert_eq!(text_refusal(FileFormat::Xlsx, formula), None, "{formula}");
    }
}
