//! The formulas of conditional formats and data validations.

use litchi_core::edit::RefusalKind;
use litchi_sheet::formula::{Expr, Function, NameRef, SheetScope, text};

use super::super::Area;
use super::{Result, refused};
use crate::formula_expr::{EncodeContext, NameToken, Root, encode_with_origin};

/// Compile a conditional-format or validation formula (text without a
/// leading `=`) into BIFF8 tokens: same-sheet references, numbers, strings,
/// operators and the built-in worksheet functions (not `CALL`,
/// `REGISTER.ID` or `EXEC`; add-in functions such as `ISODD` are not
/// built-in in BIFF8).
///
/// # Errors
///
/// Returns [`Error::Refused`](super::Error::Refused) for a formula the
/// tokenizer cannot encode.
pub fn compile_formula(formula: &str) -> Result<Vec<u8>> {
    compile(formula, None, Root::Name)
}

/// Compile a worksheet rule's formula using its first target range as the
/// origin of relative references. A formula that is only a reference keeps
/// the reference, as the source of a list validation needs.
///
/// # Errors
///
/// Returns a typed refusal for an invalid range or an unsupported formula.
pub fn compile_rule_formula(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    compile(formula, Some(origin(first_range)?), Root::Name)
}

/// [`compile_rule_formula`] for a rule that tests or compares a value: a
/// conditional format, or a validation other than a list. Excel does not
/// apply such a rule when its tokens yield a reference.
///
/// # Errors
///
/// As [`compile_rule_formula`].
pub fn compile_rule_value(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    compile(formula, Some(origin(first_range)?), Root::Cell)
}

fn origin(range: Area) -> Result<(u32, u32)> {
    if range.first_row > range.last_row
        || range.first_column > range.last_column
        || range.last_column > 255
    {
        return Err(refused(
            RefusalKind::InvalidValue,
            "the rule needs an ordered BIFF8 target range",
        ));
    }
    Ok((range.first_row.into(), range.first_column.into()))
}

/// A rule edit adds no sheet, name or add-in function to the workbook.
struct SameSheet;

impl EncodeContext for SameSheet {
    fn ixti(&mut self, _scope: &SheetScope) -> Option<u16> {
        None
    }

    fn name(&mut self, _name: &NameRef) -> Option<NameToken> {
        None
    }

    fn function(&mut self, _function: &Function) -> Option<NameToken> {
        None
    }
}

/// The tokens of a cell's formula, if they need nothing from the workbook.
pub(crate) fn compile_cell(formula: &str) -> Option<Vec<u8>> {
    tokens(formula, None, Root::Cell)
}

fn tokens(formula: &str, origin: Option<(u32, u32)>, root: Root) -> Option<Vec<u8>> {
    let expr: Expr = text::parse(formula).ok()?;
    // These run code outside the workbook.
    let mut admitted = true;
    expr.walk(&mut |node| {
        if let Expr::Call(Function::Named(name), _) = node {
            admitted &= !matches!(name.as_str(), "CALL" | "REGISTER.ID" | "EXEC");
        }
    });
    if !admitted {
        return None;
    }
    let encoded = encode_with_origin(&expr, root, &mut SameSheet, origin).ok()?;
    encoded.extra.is_empty().then_some(encoded.rgce)
}

fn compile(formula: &str, origin: Option<(u32, u32)>, root: Root) -> Result<Vec<u8>> {
    tokens(formula, origin, root).ok_or_else(|| {
        refused(
            RefusalKind::InvalidValue,
            "the formula cannot be encoded as BIFF8 tokens",
        )
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    const AREA: Area = Area {
        first_row: 1,
        last_row: 3,
        first_column: 1,
        last_column: 2,
    };

    /// The token classes of rules that Excel wrote.
    #[test]
    fn a_rule_compares_values_and_a_list_keeps_its_reference() {
        assert_eq!(
            compile_rule_value("B2>C2", AREA).unwrap(),
            [0x4C, 0, 0, 0, 0xC0, 0x4C, 0, 0, 1, 0xC0, 0x0D]
        );
        assert_eq!(compile_rule_value("$B$7", AREA).unwrap()[0], 0x44);
        assert_eq!(compile_rule_formula("$B$7:$B$9", AREA).unwrap()[0], 0x25);
        assert_eq!(compile_rule_formula("B2>C2", AREA).unwrap()[0], 0x4C);
    }

    #[test]
    fn common_functions_compile() {
        for formula in [
            "TEXT(B2,\"0.00\")=\"1.00\"",
            "COUNTIF($B$2:$C$4,B2)>1",
            "SUMIF(A1:A5,\">0\")>3",
        ] {
            assert!(compile_rule_value(formula, AREA).is_ok(), "{formula}");
        }
    }
}
