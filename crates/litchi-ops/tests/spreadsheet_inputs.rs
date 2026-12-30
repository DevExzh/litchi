//! Spreadsheet input conventions shared by individual and batch edits.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "xls", feature = "ods"))]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes, props,
};

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key} on {path}"))
        .value()
        .to_string()
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

#[test]
fn formula_marker_is_optional_and_comparisons_keep_their_equals_signs() {
    for format in [
        FileFormat::Xlsx,
        FileFormat::Xls,
        FileFormat::Xlsb,
        FileFormat::Ods,
    ] {
        let file = create(format).unwrap();
        let before = file.to_bytes().unwrap();
        let first = set("/Sheet1/B1", "formula", "=A1+1");
        let commit = file.apply(first.clone()).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let reopened = open_bytes(bytes).unwrap();
        let stored = property(&reopened, "/Sheet1/B1", "formula");
        assert!(!stored.starts_with('='), "{format:?}: {stored}");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let rule = NewNode::wire("cf")
            .prop(Key::wire("type"), "expression")
            .prop(Key::wire("formula"), "=A1=2");
        let ruled = reopened.add("/Sheet1/C1:C3", rule).unwrap();
        let ruled = open_bytes(ruled.to_bytes().unwrap()).unwrap();
        let formula = property(&ruled, "/Sheet1/cf[1]", "formula");
        assert_eq!(formula.trim_matches(['(', ')']), "A1=2", "{format:?}");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let second = set("/Sheet1/B1", "formula", "=A1+2");
            let batch = file
                .batch([first.clone(), second, first.clone()], mode)
                .unwrap();
            assert_eq!(property(batch.file(), "/Sheet1/B1", "formula"), stored);
        }
    }
}

#[test]
fn xlsx_rule_operands_and_thresholds_use_the_native_spelling() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1/C1:C4",
            NewNode::wire("cf")
                .prop(Key::wire("type"), "cellIs")
                .prop(Key::wire("operator"), "between")
                .prop(Key::wire("value1"), "=1")
                .prop(Key::wire("formula2"), "=A1+3"),
        )
        .unwrap()
        .add(
            "/Sheet1/D1:D4",
            NewNode::wire("dataBar")
                .prop(Key::wire("min"), "formula:=$A$1")
                .prop(Key::wire("max"), "formula:=50%"),
        )
        .unwrap();
    let f = open_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(property(&f, "/Sheet1/cf[1]", "value"), "1");
    assert_eq!(property(&f, "/Sheet1/cf[1]", "value2"), "A1+3");
    assert_eq!(property(&f, "/Sheet1/cf[2]", "min"), "$A$1");
    assert_eq!(property(&f, "/Sheet1/cf[2]", "max"), "50%");
    let repeated = f
        .set(
            "/Sheet1/cf[2]",
            props! { Key::wire("min") => "$A$1", Key::wire("max") => "50%" },
        )
        .unwrap();
    assert_eq!(repeated.to_bytes().unwrap(), f.to_bytes().unwrap());
    for text in ["=", "==1", "= =1"] {
        let err = f
            .set("/Sheet1/cf[1]", props! { Key::wire("VaLuE1") => text })
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("VaLuE1"));
        assert_eq!(err.code(), Code::InvalidValue);
    }
}

#[test]
fn physical_columns_round_once_and_reuse_the_width_read_from_the_file() {
    for (bytes, expected) in [
        (
            include_bytes!("../../../test-data/ooxml/xlsx/sample.xlsx").as_slice(),
            "13.7109375",
        ),
        (
            include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx")
                .as_slice(),
            "12",
        ),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        for value in ["1in", "2.54cm", "25.4mm", "72pt", "96px"] {
            let commit = file.apply(set("/Sheet1/H:I", "WiDtH", value)).unwrap();
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            let changed = commit.file().to_bytes().unwrap();
            let reopened = open_bytes(changed.clone()).unwrap();
            for path in ["/Sheet1/col[H]", "/Sheet1/col[I]"] {
                assert_eq!(property(&reopened, path, "width"), expected);
            }
            let again = reopened
                .apply(set("/Sheet1/H:I", "width", expected))
                .unwrap();
            assert_eq!(again.file().to_bytes().unwrap(), changed);
        }
    }
}

#[test]
fn repair_only_a_literal_suffix_and_preserve_other_properties_in_warning_mode() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = create(FileFormat::Xlsx).unwrap();
    let path = "/Sheet1/A1";
    let warn = Options::new().unsupported(Unsupported::Warn);
    for key in [
        "Border.All.Color",
        "border.left.COLOR",
        "border.start.COLOR",
    ] {
        for mut props in [
            Props::from_wire([(key, "#102030"), ("numfmt", "0.00\" kg")]),
            Props::from_wire([("numfmt", "0.00\" kg"), (key, "#102030")]),
        ] {
            props.push(Key::wire("border.left"), "none");
            props.push(Key::wire("value"), 3);
            let mut item = set(path, "value", "3");
            item.props = Some(props);
            let commit = file.apply_with(item.clone(), &warn).unwrap();
            assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                let bytes = batch.file().to_bytes().unwrap();
                assert_eq!(property(batch.file(), path, "numberformat"), "0.00\" kg\"");
                let again = batch
                    .file()
                    .apply(set(path, "format", "0.00\" kg\""))
                    .unwrap();
                assert_eq!(again.file().to_bytes().unwrap(), bytes);
            }
        }
    }
    for (value, reason) in [
        ("0\"", "closing quote"),
        ("0\" kg;0", "closing quote"),
        ("0\" kg0", "closing quote"),
        ("0\\", "missing character"),
        ("[Red", "closing bracket"),
        ("0;0;0;0;0", "four sections"),
    ] {
        let mut item = set(path, "NumFmt", value);
        item.props.as_mut().unwrap().push(Key::wire("value"), 3);
        let error = file.apply_with(&item, &warn).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("NumFmt"));
        assert!(error.to_string().contains(reason), "{error}");
    }
}

#[test]
fn batch_changes_use_the_last_staged_values_on_an_existing_sheet() {
    use litchi_ops::batch::{Options, Unsupported};
    let file =
        open_bytes(include_bytes!("../../../test-data/ooxml/xlsx/sample.xlsx").to_vec()).unwrap();
    let path = "/Sheet1/H12";
    let col = "/Sheet1/col[H]";
    let mut format = set(path, "numfmt", "0.00\" kg");
    format
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("Border.Color"), "#112233");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
        let result = file
            .batch_with(
                [
                    set(col, "width", "1in"),
                    set(col, "width", "35px"),
                    set(col, "width", "1in"),
                    set(path, "formula", "=2+3"),
                    set(path, "formula", "=2+4"),
                    set(path, "formula", "=2+3"),
                    format.clone(),
                    set(path, "numfmt", "0%"),
                    format.clone(),
                ],
                &options,
            )
            .unwrap();
        let reopened = open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(property(&reopened, col, "width"), "13.7109375");
        assert_eq!(property(&reopened, path, "formula"), "2+3");
        assert_eq!(property(&reopened, path, "numberformat"), "0.00\" kg\"");
    }
}

#[test]
fn an_unknown_font_only_prevents_physical_width_conversion() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = open_bytes(
        include_bytes!("../../../test-data/ooxml/xlsx/TwoSheetsOneHidden.xlsx").to_vec(),
    )
    .unwrap();
    let path = "/Sheet1/col[H]";
    let mut item = set(path, "WiDtH", "2cm");
    item.props.as_mut().unwrap().push(Key::wire("hidden"), true);
    let opts = Options::new().unsupported(Unsupported::Warn);
    let result = file.apply_with(item, &opts).unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("WiDtH"));
    assert_eq!(property(result.file(), path, "hidden"), "true");
    file.apply(set(path, "width", "11")).unwrap();
}

#[test]
fn a_bare_bound_changes_percent_and_percentile_to_number() {
    let path = "/Sheet1/cf[1]";
    for format in [FileFormat::Xlsx, FileFormat::Xls, FileFormat::Xlsb] {
        for (kind, key, initial, explicit) in [
            ("dataBar", "min", "10%", "num:10"),
            ("dataBar", "min", "percentile:10", "num:10"),
            ("dataBar", "max", "10%", "num:10"),
            ("dataBar", "max", "percentile:10", "num:10"),
            ("colorScale", "midpoint", "10%", "percentile:10"),
        ] {
            let rule = NewNode::wire(kind).prop(Key::wire(key), initial);
            let book = create(format)
                .unwrap()
                .add("/Sheet1/C1:C3", rule)
                .unwrap()
                .file;
            let before = book.to_bytes().unwrap();
            let expected = book
                .apply(set(path, key, explicit))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap();
            assert!(expected != before, "{format:?} {key} {initial}");
            let item = set(path, key, "10");
            let single = book.apply(item.clone()).unwrap();
            assert!(
                single.file().to_bytes().unwrap() == expected,
                "{format:?} {key} {initial}"
            );
            assert!(
                single
                    .patch()
                    .inverse()
                    .apply(single.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = book.batch([item.clone()], mode).unwrap();
                assert!(
                    batch.file().to_bytes().unwrap() == expected,
                    "{format:?} {key} {initial} {mode:?}"
                );
                assert!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == before
                );
            }
        }
    }
}

#[test]
fn a_mixed_bound_edit_updates_both_kinds_and_preserves_repeated_formulas() {
    for format in [FileFormat::Xlsx, FileFormat::Xls, FileFormat::Xlsb] {
        let make_bar = |min: &'static str, max: &'static str| {
            create(format)
                .unwrap()
                .add(
                    "/Sheet1/C1:C3",
                    NewNode::wire("dataBar")
                        .prop(Key::wire("min"), min)
                        .prop(Key::wire("max"), max),
                )
                .unwrap()
                .file
        };
        let path = "/Sheet1/cf[1]";
        let book = make_bar("10%", "90%");
        let expected = book
            .set(path, Props::from_wire([("min", "num:10"), ("max", "95")]))
            .unwrap();
        for props in [
            [("min", "10"), ("max", "95")],
            [("max", "95"), ("min", "10")],
        ] {
            let actual = book.set(path, Props::from_wire(props)).unwrap();
            assert!(
                actual.to_bytes().unwrap() == expected.to_bytes().unwrap(),
                "{format:?}"
            );
        }
        let book = make_bar("formula:=$A$1", "formula:=50%");
        let repeated = book
            .set(
                path,
                Props::from_wire([
                    ("min", property(&book, path, "min")),
                    ("max", property(&book, path, "max")),
                ]),
            )
            .unwrap();
        assert!(
            repeated.to_bytes().unwrap() == book.to_bytes().unwrap(),
            "{format:?}"
        );
    }
}

#[test]
fn ambiguous_number_format_suffixes_explain_how_to_quote_the_unit() {
    let file = create(FileFormat::Xlsx).unwrap();
    for code in ["0\" m²", "0\" °C", "0.00\" kg/m"] {
        let error = file.apply(set("/Sheet1/B1", "NumFmt", code)).unwrap_err();
        assert_eq!(error.property_wire(), Some("NumFmt"));
        assert_eq!(error.code(), Code::InvalidValue);
        assert!(error.message().contains("closing quote"), "{error}");
    }
}

#[test]
fn a_space_before_the_formula_marker_preserves_the_expression() {
    for format in [
        FileFormat::Ods,
        FileFormat::Xlsb,
        FileFormat::Xls,
        FileFormat::Xlsx,
    ] {
        let file = create(format).unwrap();
        let path = "/Sheet1/B1";
        let write = |v| {
            file.apply(set(path, "formula", v))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap()
        };
        assert!(write(" =A1+1") == write("=A1+1"), "{format:?}");
    }
}

#[test]
fn border_colors_keep_each_cells_line_and_replay_on_both_excel_dialects() {
    let strict = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-visual-analytics-strict.xlsx"
    );
    for file in [
        create(FileFormat::Xlsx).unwrap(),
        open_bytes(strict.to_vec()).unwrap(),
    ] {
        let path = "/sheet[1]/J42";
        let range = "/sheet[1]/J42:K42";
        let original = file.apply(set(path, "border.start", "double")).unwrap();
        assert_eq!(property(original.file(), path, "border.left"), "double");
        let populated = original
            .file()
            .apply(set(range, "value", "sample"))
            .unwrap();
        let file = populated.file();
        let before = file.to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let color = set(range, "border.start.color", "#112233");
            let other = set(range, "border.left.color", "#abcdef");
            let batch = file
                .batch([color.clone(), other, color.clone()], mode)
                .unwrap();
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            let bytes = batch.file().to_bytes().unwrap();
            let book = open_bytes(bytes.clone()).unwrap();
            assert_eq!(book.apply(color).unwrap().file().to_bytes().unwrap(), bytes);
            let dump = book.dump().unwrap();
            let replay = create(FileFormat::Xlsx)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for f in [&book, replay.file()] {
                for (at, line) in [(path, "double"), ("/sheet[1]/K42", "thin")] {
                    assert_eq!(property(f, at, "border.left"), line);
                    assert_eq!(property(f, at, "border.left.color"), "#112233");
                }
            }
        }
        for pair in [
            [("border.end", "thick"), ("border.end.color", "#112233")],
            [("border.end.color", "#112233"), ("border.end", "thick")],
        ] {
            let book = file.set(path, Props::from_wire(pair)).unwrap();
            assert_eq!(property(&book, path, "border.right"), "thick");
            assert_eq!(property(&book, path, "border.right.color"), "#112233");
        }
        for pair in [
            [("border.start", "thin"), ("border.left", "thick")],
            [("border.left", "thick"), ("border.start", "thin")],
        ] {
            assert_eq!(
                file.set(path, Props::from_wire(pair)).unwrap_err().code(),
                Code::InvalidArgument
            );
        }
    }
}
