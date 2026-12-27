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

fn replace_sheet(
    file: &litchi_ops::File,
    part: &str,
    replace: impl FnOnce(&[u8]) -> Vec<u8>,
) -> litchi_ops::File {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter, SourceLimits};

    let mut package =
        OpcPackage::from_vec(file.to_bytes().unwrap(), SourceLimits::default()).unwrap();
    let uri = PackURI::new(part).unwrap();
    let sheet = package.get_part_mut(&uri).unwrap();
    let bytes = replace(sheet.blob());
    sheet.set_blob(bytes);
    litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap()).unwrap()
}

#[test]
fn xlsx_checks_only_changed_operands_inside_a_group() {
    let file = replace_sheet(
        &create(FileFormat::Xlsx).unwrap(),
        "/xl/worksheets/sheet1.xml",
        |_| {
            br#"
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData/>
        <conditionalFormatting sqref="H2:H5">
            <cfRule type="expression" priority="1"><formula>A1>1</formula></cfRule>
            <cfRule type="expression" priority="2"><formula>SUM((A1,B1))>1</formula></cfRule>
        </conditionalFormatting>
        <conditionalFormatting sqref="H2:H5">
            <cfRule type="cellIs" operator="between" priority="3"><formula>1</formula><formula>A1:B2 B1:B3</formula></cfRule>
        </conditionalFormatting>
        <conditionalFormatting sqref="H7:H9">
            <cfRule type="colorScale" priority="4"><colorScale>
                <cfvo type="min"/><cfvo type="formula" val="MATCH(A1,{1,2,3},0)"/><cfvo type="max"/>
                <color rgb="FFFF0000"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/>
            </colorScale></cfRule>
        </conditionalFormatting>
        <conditionalFormatting sqref="I7:I9">
            <cfRule type="iconSet" priority="5"><iconSet iconSet="3Arrows">
                <cfvo type="percent" val="0"/><cfvo type="formula" val="SUM((A1,B1))"/><cfvo type="percent" val="67"/>
            </iconSet></cfRule>
        </conditionalFormatting>
        </worksheet>"#.to_vec()
        },
    );
    for (path, key, value) in [
        ("/Sheet1/cf[1]", "formula", "A1>9"),
        ("/Sheet1/cf[1]", "ref", "H2:H8"),
        ("/Sheet1/cf[2]", "value", "2"),
        ("/Sheet1/cf[2]", "operator", "notBetween"),
        ("/Sheet1/cf[3]", "minColor", "00FF00"),
        ("/Sheet1/cf[4]", "ref", "I2:I8"),
    ] {
        let out = file.set(path, props! {Key::wire(key) => value}).unwrap();
        assert!(
            out.to_bytes().unwrap() != file.to_bytes().unwrap(),
            "{path} {key}"
        );
    }
    let err = file
        .set("/Sheet1/cf[2]", props! {Key::wire("value2") => "(A1,B1)"})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("value2"));
}

#[test]
fn xlsb_survives_recompiling_a_retained_operand() {
    use litchi_xlsb::package::formula::text::Compiler;

    let mut file = create(FileFormat::Xlsb).unwrap();
    let placeholder = r#""abcdefgh""#;
    for node in [
        NewNode::wire("cf")
            .prop(Key::wire("type"), "cellIs")
            .prop(Key::wire("operator"), "between")
            .prop(Key::wire("value"), "1")
            .prop(Key::wire("value2"), placeholder),
        NewNode::wire("dataValidation")
            .prop(Key::wire("type"), "custom")
            .prop(Key::wire("formula1"), placeholder),
    ] {
        file = file.add("/Sheet1/C1:C3", node).unwrap().file;
    }
    // Both token sequences have the same length, so the headers stay valid.
    let file = replace_sheet(&file, "/xl/worksheets/sheet1.bin", |sheet| {
        let original = Compiler::compile_shared(placeholder, 0, 2).unwrap().rgce;
        let union = Compiler::compile_shared("(A1,B1)", 0, 2).unwrap().rgce;
        let mut bytes = sheet.to_vec();
        for _ in 0..2 {
            let pos = bytes
                .windows(original.len())
                .position(|v| v == original)
                .unwrap();
            bytes[pos..pos + original.len()].copy_from_slice(&union);
        }
        bytes
    });
    for (path, key, value) in [
        ("/Sheet1/cf[1]", "value", "2"),
        ("/Sheet1/cf[1]", "operator", "notBetween"),
        ("/Sheet1/cf[1]", "ref", "H2:H8"),
        ("/Sheet1/validation[1]", "ref", "H2:H8"),
    ] {
        let out = file.set(path, props! {Key::wire(key) => value}).unwrap();
        assert!(
            out.to_bytes().unwrap() != file.to_bytes().unwrap(),
            "{path} {key}"
        );
    }
    let path = "/Sheet1/cf[1]";
    let current = file
        .get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "value2")
        .unwrap()
        .value()
        .to_string();
    assert_eq!(
        file.set(path, props! {Key::wire("value2") => current})
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn existing_operands_can_be_repeated_alongside_an_edit() {
    let file = replace_sheet(
        &create(FileFormat::Xlsx).unwrap(),
        "/xl/worksheets/sheet1.xml",
        |_| {
            br#"
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData/>
        <conditionalFormatting sqref="C1">
            <cfRule type="expression" priority="1"><formula>SUM((A1,B1))</formula></cfRule>
        </conditionalFormatting>
        <dataValidations count="1"><dataValidation type="whole" operator="between" sqref="C2"><formula1>1</formula1><formula2>SUM((A1,B1))</formula2></dataValidation></dataValidations>
        </worksheet>"#.to_vec()
        },
    );
    for (path, key, other, value) in [
        ("/Sheet1/cf[1]", "formula", "stopIfTrue", "true"),
        ("/Sheet1/validation[1]", "formula2", "formula1", "2"),
    ] {
        let same = "SUM((A1,B1))";
        let before = file.to_bytes().unwrap();
        assert_eq!(
            file.set(path, props! { Key::wire(key) => same })
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let expected = file
            .set(path, props! { Key::wire(other) => value })
            .unwrap()
            .to_bytes()
            .unwrap();
        for assignments in [
            props! { Key::wire(key) => same, Key::wire(other) => value },
            props! { Key::wire(other) => value, Key::wire(key) => same },
        ] {
            assert_eq!(
                file.set(path, assignments).unwrap().to_bytes().unwrap(),
                expected
            );
        }
    }
}

#[test]
fn formula_errors_locate_the_operand_and_suggest_a_replacement() {
    for format in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let sheet = create(format)
            .unwrap()
            .add(
                "/Sheet1/C1",
                NewNode::wire("cf")
                    .prop(Key::wire("type"), "expression")
                    .prop(Key::wire("formula"), "A1>0"),
            )
            .unwrap()
            .file;
        let err = sheet
            .set("/Sheet1/cf[1]", props! {Key::wire("FoRmUlA") => "(A1,B1)"})
            .unwrap_err();
        for part in ["Sheet1", "cf[1]", "FoRmUlA", "union"] {
            assert!(err.message().contains(part), "{err}");
        }
        assert!(err.suggestion().unwrap().contains("SUM(A1,B1)"));
        let clock = if format == FileFormat::Xlsx {
            "9:00"
        } else {
            "09:00:00"
        };
        let validation = NewNode::wire("dataValidation")
            .prop(Key::wire("type"), "time")
            .prop(Key::wire("operator"), "greaterThan")
            .prop(Key::wire("Formula1"), clock);
        let err = sheet.add("/Sheet1/A1", validation).unwrap_err();
        assert!(
            err.message().contains("Sheet1")
                && err.message().contains("Formula1")
                && err.message().contains("dataValidation"),
            "{err}"
        );
        assert!(!err.message().contains("range operator"));
        assert!(err.suggestion().unwrap().contains("fraction"));
        if format != FileFormat::Xlsb {
            for formula in ["AND (A1>1)", "NOT (A1)", "SUM (A1:B2)>1"] {
                let err = sheet
                    .set("/Sheet1/cf[1]", props! {Key::wire("formula") => formula})
                    .unwrap_err();
                assert!(
                    err.message().contains("space") && !err.message().contains("intersection"),
                    "{err}"
                );
                assert!(err.suggestion().unwrap().contains("space"));
            }
        }
    }
}

#[test]
fn external_rule_references_need_the_corresponding_workbook_link() {
    let empty = create(FileFormat::Xlsx).unwrap();
    let linked = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/external-refs.xlsx"
        )
        .to_vec(),
    )
    .unwrap();
    let node = |formula: &str| {
        NewNode::wire("cf")
            .prop(Key::wire("type"), "expression")
            .prop(Key::wire("formula"), formula.to_owned())
    };
    for text in ["[1]Sheet1!A1>1", "'[1]Sheet1'!A1>1", "[1]!Goal>1"] {
        let err = empty.add("/Sheet1/H2", node(text)).unwrap_err();
        assert!(err.message().contains("external"), "{err}");
        assert_eq!(err.property_wire(), Some("formula"));
    }
    linked.add("/Sheet1/H2", node("[1]Sheet1!A1>1")).unwrap();
    let bar = NewNode::wire("dataBar")
        .prop(Key::wire("min"), "formula:[999]Sheet1!A1")
        .prop(Key::wire("negativeColor"), "00FF00");
    assert_eq!(
        linked.add("/Sheet1/H2", bar).unwrap_err().property_wire(),
        Some("min")
    );
    let validation = NewNode::wire("dataValidation")
        .prop(Key::wire("type"), "custom")
        .prop(Key::wire("formula1"), "=[1]Sheet1!A1>1");
    assert_eq!(
        empty
            .add("/Sheet1/H2", validation)
            .unwrap_err()
            .property_wire(),
        Some("formula1")
    );
    empty
        .add("/Sheet1/H2", node(r#"A1="[1]Sheet1!A1""#))
        .unwrap();
}
