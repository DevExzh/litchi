use super::Compiler;
use crate::formula::{Parser, function_table::BUILTIN_FUNCTIONS};
use crate::raw::Limits;

#[test]
fn whole_column_calls_match_excel() {
    // One Excel-saved call per worksheet function in Ftab order. Each
    // argument is A:A. The last token records the arity of variadic calls.
    let mut data =
        include_bytes!("../../../../../../test-data/xlsb/formulas/columns.bin").as_slice();
    for &(id, name, min, max) in BUILTIN_FUNCTIONS {
        let size = usize::from(u16::from_le_bytes([data[0], data[1]]));
        let (expected, rest) = data[2..].split_at(size);
        data = rest;
        assert!(expected.ends_with(&id.to_le_bytes()), "{name}");
        let count = if min == max { min } else { expected[size - 3] };
        let args = vec!["A:A"; usize::from(count)].join(",");
        let text = format!("{name}({args})");
        let compiled = Compiler::compile(&text).unwrap();
        assert_eq!(compiled.rgce, expected, "{text}");
        Parser::new(expected, Limits::DEFAULT).parse().unwrap();
    }
    assert!(data.is_empty());
}

#[test]
fn classes_follow_the_formula_owner_and_nested_calls() {
    use super::BuilderContext;
    use litchi_sheet::formula::classes::Slot;
    let context = BuilderContext::new(vec!["Data".to_owned()]);
    let cell = Slot::root(false, false);
    let array = Slot::root(false, true);
    let list = Slot::root(true, false);
    let name = Slot::root(true, true);
    for (root, origin, text, expected) in [
        (
            name,
            None,
            "CELL(Data!$A$1,Data!$A$1)",
            &[0x5a, 0x3a, 0x62][..],
        ),
        (
            name,
            None,
            "HYPERLINK(Data!$A$1,Data!$A$1)",
            &[0x5a, 0x7a, 0x62],
        ),
        (cell, None, "SUM(ABS(A1:A2))", &[0x45, 0x41][..]),
        (array, None, "SUM(ABS(A1:A2))", &[0x65, 0x61]),
        (array, Some((0, 0)), "SUM(ABS(A1:A2))", &[0x6d, 0x61]),
        (cell, Some((0, 0)), "SUM(ABS(A1:A2))", &[0x4d, 0x41]),
        (
            list,
            Some((0, 0)),
            "IF(A1,B1:B2,A1:A2)",
            &[0x4c, 0x2d, 0x2d, 0x22],
        ),
        (
            name,
            None,
            "IFERROR(Data!$A$1,Data!$A$2)",
            &[0x7a, 0x3a, 0x61],
        ),
        (
            cell,
            None,
            "SUMPRODUCT(IFERROR(A1:A2,B1:B2))",
            &[0x45, 0x25, 0x61, 0x42],
        ),
        (
            cell,
            None,
            "SUMPRODUCT(ABS(A1:A2),B1:B2)",
            &[0x65, 0x61, 0x65, 0x42],
        ),
        (
            cell,
            None,
            "NETWORKDAYS({1,2},{1,2},{1,2})",
            &[0x40, 0x40, 0x60, 0x42],
        ),
    ] {
        let parsed = context.compile_in(text, 0, origin, root).unwrap();
        let tokens =
            Parser::with_base_cell_and_extra(&parsed.rgce, &parsed.rgcb, 0, 0, Limits::DEFAULT)
                .parse_spanned()
                .unwrap();
        let classes: Vec<_> = tokens
            .iter()
            .map(|(_, s)| parsed.rgce[s.start])
            .filter(|b| *b >= 0x20)
            .collect();
        assert_eq!(classes, expected, "{root:?} {text}");
    }
    assert_eq!(
        context.compile("Data!A:A", 0).unwrap(),
        context.compile("Data!A$1:A$1048576", 0).unwrap()
    );
}

#[test]
fn compatibility_names_use_the_native_worksheet_call() {
    for formula in [
        "IFERROR(A1,2)",
        "COUNTIFS(A1:A2,3)",
        "SUMIFS(A1:A2,B1:B2,4)",
    ] {
        let compiled = Compiler::compile(&format!("_xlfn.{formula}")).unwrap();
        assert_eq!(compiled, Compiler::compile(formula).unwrap());
        let tokens = Parser::new(&compiled.rgce, Limits::DEFAULT)
            .parse()
            .unwrap();
        assert_eq!(
            crate::formula::Compiler::try_tokens_to_string(&tokens).unwrap(),
            formula
        );
    }
    assert_eq!(
        Compiler::compile("LOG10 (A5)").unwrap(),
        Compiler::compile("LOG10(A5)").unwrap()
    );
    assert!(
        Compiler::compile("_xlfn.XLOOKUP (1,A1:A2,B1:B2)")
            .unwrap_err()
            .to_string()
            .contains("XLOOKUP")
    );
}

#[test]
fn omit_only_the_volatile_marker_at_the_token_limit() {
    let expression = "A1+".repeat(2047) + "RAND()";
    let encoded = Compiler::compile(&expression).unwrap();
    assert!(encoded.rgce.starts_with(&[0x19, 1, 0, 0]));
    assert_eq!(encoded.rgce.len(), 16_383);
    // Excel recalculates the unmarked expression and preserves its tokens.
    let long = expression + "*0";
    let unmarked = Compiler::compile(&long).unwrap();
    assert_eq!(unmarked.rgce.len(), 16_383);
    assert!(!unmarked.rgce.starts_with(&[0x19, 1]));
    let tokens = Parser::new(&unmarked.rgce, Limits::DEFAULT)
        .parse()
        .unwrap();
    let displayed = crate::formula::Compiler::try_tokens_to_string(&tokens).unwrap();
    assert_eq!(Compiler::compile(&displayed).unwrap(), unmarked);
    assert_eq!(
        Compiler::compile(&(long.clone() + "%")).unwrap().rgce.len(),
        16_384
    );
    assert!(Compiler::compile(&(long + "%%")).is_err());
}

#[test]
fn malformed_unsupported_calls_are_invalid() {
    use crate::package::PackageError;
    for text in [
        "XLOOKUP(",
        "XLOOKUP(1,A1:A2,B1:B2)+",
        "SUM(_xlfn.XLOOKUP(1,A1:A2,B1:B2),1+)",
        "IF(1,XLOOKUP(2,A1,A2),ABS(3)",
        "SUM(XLOOKUP(1+,A1,A2),2)",
        "XLOOKUP(1,A1,A2))",
    ] {
        assert!(
            matches!(
                Compiler::compile(text),
                Err(PackageError::InvalidFormula(_))
            ),
            "{text}"
        );
    }
    for text in [
        "SUM(XLOOKUP(1,A1:A2,B1:B2),1)",
        "XLOOKUP(1,Data!A1:A2,Data!B1:B2)",
    ] {
        assert!(
            matches!(Compiler::compile(text), Err(PackageError::UnsupportedFunction(name)) if name == "XLOOKUP"),
            "{text}"
        );
    }
}

#[test]
fn odd_last_yield_has_one_optional_argument() {
    for n in 6..=9 {
        let formula = format!("ODDLYIELD({})", vec!["1"; n].join(","));
        assert_eq!(
            Compiler::compile(&formula).is_ok(),
            (7..=8).contains(&n),
            "{formula}"
        );
    }
}
