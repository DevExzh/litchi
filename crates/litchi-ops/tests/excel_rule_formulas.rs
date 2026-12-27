//! Formula operands of conditional formats and data validation.
#![cfg(all(feature = "xls", feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{Code, Key, NewNode, create, props};

#[test]
fn rejected_rule_operands_name_the_assignment() {
    for format in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let book = create(format).unwrap();
        let bytes = book.to_bytes().unwrap();
        for (kind, key) in [
            ("expression", "FoRmUlA"),
            ("cellIs", "value1"),
            ("between", "formula2"),
            ("dataBar", "MiN"),
            ("dataBar", "max"),
            ("colorScale", "midpoint"),
            ("custom", "formula1"),
            ("whole", "Formula2"),
            ("decimal", "formula1"),
            ("date", "formula1"),
            ("time", "formula1"),
            ("textLength", "formula1"),
            ("list", "formula1"),
        ] {
            let threshold = matches!(kind, "dataBar" | "colorScale");
            let node = match kind {
                "expression" | "dataBar" | "colorScale" => NewNode::wire("cf"),
                "cellIs" => NewNode::wire("cf").prop(Key::wire("operator"), "greaterThan"),
                "between" => NewNode::wire("cf")
                    .prop(Key::wire("operator"), "between")
                    .prop(Key::wire("value"), "0"),
                "custom" | "list" => NewNode::wire("dataValidation"),
                "whole" => NewNode::wire("dataValidation").prop(Key::wire("formula1"), "0"),
                _ => NewNode::wire("dataValidation").prop(Key::wire("operator"), "greaterThan"),
            };
            for formula in ["(A1,B1)", "A1:B2 B1:B3", "{1,2}", "A1:INDEX(A1:A5,2)"] {
                if format == FileFormat::Xls && formula.contains("INDEX") {
                    // BIFF8 checks the consumer's operand class while encoding.
                    continue;
                }
                let value = match kind {
                    "list" => format!("={formula}"),
                    _ if threshold => format!("formula:{formula}"),
                    _ => formula.to_owned(),
                };
                let rule = node.clone().prop(Key::wire(key), value).prop(
                    Key::wire("type"),
                    if kind == "between" { "cellIs" } else { kind },
                );
                let err = book.add("/Sheet1/C2:C5", rule).unwrap_err();
                let code = if threshold {
                    Code::UnsupportedProperty
                } else {
                    Code::InvalidValue
                };
                assert_eq!(err.code(), code, "{format:?} {kind} {formula}: {err}");
                assert_eq!(err.property_wire(), Some(key), "{format:?} {kind}: {err}");
            }
        }
        assert_eq!(book.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn literal_lists_and_cell_formulas_do_not_follow_rule_syntax() {
    for format in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let book = create(format).unwrap();
        for formula in ["A1:B2", "SUM(A1,B1)>0", r#"A1="a,b {1,2}""#] {
            let node = NewNode::wire("cf")
                .prop(Key::wire("type"), "expression")
                .prop(Key::wire("formula"), formula);
            book.add("/Sheet1/C2:C5", node).unwrap();
        }
        book.add(
            "/Sheet1/C2:C5",
            NewNode::wire("dataValidation")
                .prop(Key::wire("formula1"), "A1,B1")
                .prop(Key::wire("type"), "list"),
        )
        .unwrap();
        book.set(
            "/Sheet1/C1",
            props! {Key::wire("formula") => "SUM((A1,B1))"},
        )
        .unwrap();
    }
}

#[test]
fn a_function_argument_can_be_a_reference_in_xlsb() {
    for format in [FileFormat::Xlsb, FileFormat::Xlsx] {
        let book = create(format).unwrap();
        for formula in [
            "SUM((A1,B1))>0",
            "SUM(A1:B2 B1:B3)>0",
            "sum (A1,B1)",
            "LOG10 (A1)",
            "SUM({1,2})>0",
        ] {
            let node = NewNode::wire("dataValidation")
                .prop(Key::wire("type"), "custom")
                .prop(Key::wire("formula1"), formula);
            let result = book.add("/Sheet1/C2:C5", node);
            if format == FileFormat::Xlsb && !formula.contains('{') {
                result.unwrap();
            } else {
                assert_eq!(result.unwrap_err().property_wire(), Some("formula1"));
            }
        }
    }
}

#[test]
fn a_bad_threshold_does_not_change_the_other_end() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1/C2:C5",
            NewNode::wire("dataBar").prop(Key::wire("max"), "10"),
        )
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    for value in [
        "A1:INDEX(A1:A3,2)",
        "SUM(A1:INDEX(A1:A3,2))",
        "Sales[Total]",
        "GET.CELL(1,A1)",
        "EVALUATE(\"2\")",
    ] {
        for props in [
            props! {Key::wire("max") => "12", Key::wire("MiN") => format!("formula:{value}")},
            props! {Key::wire("MiN") => format!("formula:{value}"), Key::wire("max") => "12"},
        ] {
            let err = file.set("/Sheet1/cf[1]", props).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("MiN"));
        }
    }
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn warning_mode_keeps_the_old_operand_and_applies_the_other_key() {
    use litchi_ops::batch::{ItemResult, Options, Unsupported};
    use litchi_ops::{BatchItem, BatchMode, Props};

    for format in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let file = create(format)
            .unwrap()
            .add(
                "/Sheet1/C2:C5",
                NewNode::wire("cf")
                    .prop(Key::wire("type"), "expression")
                    .prop(Key::wire("formula"), "A1>0"),
            )
            .unwrap()
            .file;
        let path = "/Sheet1/cf[1]";
        let mut edit = BatchItem::new("set");
        edit.path = Some(path.into());
        let bad = ("FoRmUlA1", "(A1,B1)");
        let valid = ("stopIfTrue", "true");
        let mut first = BatchItem::new("set");
        first.path = Some("/Sheet1/A1".into());
        first.props = Some(Props::from_wire([("value", "2")]));
        for pairs in [[bad, valid], [valid, bad]] {
            edit.props = Some(Props::from_wire(pairs));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&edit, &warn).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(bad.0));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file
                    .batch_with(&[first.clone(), edit.clone()], &warn.mode(mode))
                    .unwrap();
                let ItemResult::Applied(applied) = &result.value()[1] else {
                    panic!("second edit failed")
                };
                assert_eq!(applied.warnings[0].property_wire(), Some(bad.0));
                assert!(applied.changed);
                let props = result.file().get(path).unwrap();
                assert!(
                    props
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "stopIfTrue" && p.value().to_string() == "true")
                );
            }
        }
    }
}

#[test]
fn xlsx_time_bounds_use_day_fractions_in_either_key_order() {
    let book = create(FileFormat::Xlsx).unwrap();
    let mut bounds = [
        ("formula1", "09:00:00"),
        ("formula2", "17:00:00"),
        ("type", "time"),
    ];
    for _ in 0..2 {
        let mut node = NewNode::wire("dataValidation");
        for (key, value) in bounds {
            node = node.prop(Key::wire(key), value);
        }
        let result = book.add("/Sheet1/B2:B50", node).unwrap().file;
        let path = "/Sheet1/dataValidation[1]";
        let prop = |name: &str| {
            result
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == name)
                .unwrap()
                .value()
                .to_string()
        };
        assert_eq!(prop("formula1"), "0.375");
        assert_eq!(prop("formula2"), (17.0_f64 / 24.0).to_string());
        let invalid = result
            .set(path, props! {Key::wire("Formula1") => "09:70:00"})
            .unwrap_err();
        assert_eq!(invalid.code(), Code::InvalidValue);
        assert_eq!(invalid.property_wire(), Some("Formula1"));
        bounds.reverse();
    }
}
