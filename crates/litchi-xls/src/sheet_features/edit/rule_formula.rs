//! The formulas of conditional formats and data validations.

use litchi_core::edit::RefusalKind;

use super::super::Area;
use super::{Result, refused};
use crate::formula_expr::{
    Kind,
    same_sheet::{compile_rule, gives_reference},
};

/// Compile a conditional-format or validation formula (text without a
/// leading `=`) into BIFF8 tokens: same-sheet references, numbers, strings,
/// operators and the built-in worksheet functions (not those that only macro
/// sheets call, such as `CALL`; add-in functions such as `ISODD` are not
/// built-in in BIFF8). Excel opens no rule with a union or an intersection.
///
/// # Errors
///
/// Returns [`Error::Refused`](super::Error::Refused) for a formula the
/// tokenizer cannot encode.
///
/// A formula that gives a reference compiles as the source of a list, any
/// other as a conditional format. [`compile_rule_value`],
/// [`compile_validation_value`] and [`compile_rule_formula`] name the kind.
pub fn compile_formula(formula: &str) -> Result<Vec<u8>> {
    // Only the source of a list is a reference and not a value.
    let kind = if gives_reference(formula) {
        Kind::ListSource(None)
    } else {
        Kind::Format(None)
    };
    compile(formula, kind)
}

/// Compile the source of a list validation using its first target range as
/// the origin of relative references. A formula that is only a reference
/// keeps the reference.
///
/// # Errors
///
/// Returns a typed refusal for an invalid range or an unsupported formula.
pub fn compile_rule_formula(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    compile(formula, Kind::ListSource(Some(origin(first_range)?)))
}

/// [`compile_rule_formula`] for a conditional format. Excel does not
/// apply such a rule when its tokens yield a reference, and does not open one
/// that is an area alone; the area is written in parentheses.
///
/// # Errors
///
/// As [`compile_rule_formula`].
pub fn compile_rule_value(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    compile(formula, Kind::Format(Some(origin(first_range)?)))
}

/// [`compile_rule_value`] for a validation other than a list. Excel
/// calculates it as the formula of a cell, and a conditional format as an
/// array formula.
///
/// # Errors
///
/// As [`compile_rule_formula`].
pub fn compile_validation_value(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    compile(formula, Kind::Validation(Some(origin(first_range)?)))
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

fn compile(formula: &str, kind: Kind) -> Result<Vec<u8>> {
    compile_rule(formula, kind).map_err(|_error| {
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
        assert_eq!(compile_formula("$B$7:$B$9").unwrap()[0], 0x25);
        assert_eq!(compile_formula("$B$7>1").unwrap()[0], 0x44);
    }

    #[test]
    fn an_area_alone_gets_the_parentheses_excel_needs() {
        let tokens = compile_rule_value("$A$1:$B$2", AREA).unwrap();
        assert_eq!(tokens, [0x45, 0, 0, 1, 0, 0, 0, 1, 0, 0x15]);
        assert_eq!(compile_rule_value("($A$1:$B$2)", AREA).unwrap(), tokens);
        assert_eq!(compile_rule_value("C:C", AREA).unwrap()[9], 0x15);
        assert_eq!(compile_rule_formula("$A$1:$B$2", AREA).unwrap().len(), 9);
    }

    #[test]
    fn what_excel_does_not_open_in_a_rule_is_refused() {
        for formula in [
            "SUM(A1:B2 B1:B3)>0",
            "(A1:B2 B1:B3)>0",
            "A1:B2 B1:B3",
            "SUM(($A$1,$B$1))>0",
            "$A$1:($A$5)>0",
            "SUM({1,2})>0",
        ] {
            assert!(compile_rule_value(formula, AREA).is_err(), "{formula}");
            assert!(compile_rule_formula(formula, AREA).is_err(), "{formula}");
        }
    }

    #[test]
    fn a_range_operator_can_give_a_function_its_cells() {
        assert!(compile_rule_value("SUM($A$1:($A$5))", AREA).is_ok());
        assert!(compile_rule_value("$A$1:($A$5)", AREA).is_err());
    }

    #[test]
    fn functions_of_macro_sheets_are_refused() {
        for name in [
            "EVALUATE(\"1\")",
            "GOTO(A1)",
            "RETURN(1)",
            "ERROR(1)",
            "STEP()",
            "ABSREF(\"R1C1\",A1)",
            "GET.CELL(1,A1)",
            "CALL(\"x\")",
        ] {
            let formula = format!("1+{name}>0");
            assert!(compile_rule_value(&formula, AREA).is_err(), "{formula}");
        }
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
