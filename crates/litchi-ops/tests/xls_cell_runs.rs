//! XLS rich-string arrays and run-node edits on the same cell.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, props};

const RUNS: &str = r##"[{"text":"😀水"},{"text":"x","font":"Calibri","size":"12.5pt","bold":true,"italic":true,"strike":true,"underline":"dbl","superscript":true,"color":"#FF0000"}]"##;
const CELL: &str = "/Sheet1/A1";
const RUN: &str = "/Sheet1/A1/r[2]";

fn value(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
        .unwrap_or_default()
}

#[test]
fn identical_text_different_fonts_and_exact_undo() {
    let book = create(FileFormat::Xls).unwrap();
    let before = book.to_bytes().unwrap();
    let commit = book
        .edit(|edit| {
            for (cell, text) in [
                (CELL, RUNS),
                ("/Sheet1/B1", RUNS),
                (
                    "/Sheet1/C1",
                    r#"[{"text":"😀水"},{"text":"x","italic":true}]"#,
                ),
            ] {
                edit.set(cell, props! {Key::wire("runs")=>text})?;
            }
            edit.set("/Sheet1/D1", props! {Key::wire("value")=>"😀水x"})
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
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
    let bytes = commit.file().to_bytes().unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("text.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [
        litchi_ops::open_bytes(bytes.clone()).unwrap(),
        litchi_ops::open(path).unwrap(),
    ] {
        let json = value(&file, CELL, "runs");
        assert_eq!(value(&file, "/Sheet1/B1", "runs"), json);
        assert_ne!(value(&file, "/Sheet1/C1", "runs"), json);
        assert_eq!(value(&file, "/Sheet1/D1", "runs"), "");
        assert_eq!(value(&file, RUN, "strike"), "true");
        assert_eq!(value(&file, RUN, "underline"), "double");
        assert_eq!(
            file.set(CELL, props! {Key::wire("runs")=>json.clone()})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let changed = file
            .set(
                RUN,
                Props::from_wire([
                    ("font.underline", "singleAccounting"),
                    ("font.strike", "false"),
                ]),
            )
            .unwrap();
        assert_eq!(value(&changed, RUN, "underline"), "singleAccounting");
        assert_eq!(value(&changed, RUN, "strike"), "");
        assert_eq!(value(&changed, "/Sheet1/B1", "runs"), json);
        let dump = changed.dump().unwrap();
        let replay = book.batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(
            value(replay.file(), CELL, "runs"),
            value(&changed, CELL, "runs")
        );
        assert_eq!(value(replay.file(), "/Sheet1/B1", "runs"), json);
    }
}

#[test]
fn arrays_and_node_edits_observe_staged_fonts() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A1")
                .prop(Key::wire("runs"), RUNS)
                .prop(Key::wire("fill"), "#FFFF00"),
        )
        .unwrap()
        .file;
    assert_eq!(value(&file, CELL, "fill"), "#FFFF00");
    let commit = file
        .edit(|edit| {
            for (strike, underline) in [(false, "none"), (true, "double")] {
                edit.set(
                    RUN,
                    props! {Key::wire("strike")=>strike,Key::wire("underline")=>underline},
                )?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(
        value(commit.file(), CELL, "runs"),
        value(&file, CELL, "runs")
    );
    let changed = commit
        .file()
        .set(CELL, props! {Key::wire("runs")=>r#"[{"text":"plain"}]"#})
        .unwrap();
    assert_eq!(value(&changed, CELL, "runs"), "");
    assert_eq!(value(&changed, CELL, "fill"), "#FFFF00");
}

#[test]
fn arrays_cross_continue_boundaries() {
    let mut list = vec![r#"{"text":"😀","bold":true}"#; 2150];
    list.push(r#"{"text":"last","subscript":true}"#);
    let book = create(FileFormat::Xls).unwrap();
    let added = book
        .set(
            CELL,
            props! {Key::wire("runs")=>format!("[{}]",list.join(","))},
        )
        .unwrap();
    let file = litchi_ops::open_bytes(added.to_bytes().unwrap()).unwrap();
    assert_eq!(value(&file, "/Sheet1/A1/r[2151]", "text"), "last");
    assert_eq!(value(&file, "/Sheet1/A1/r[2151]", "subscript"), "true");
}

#[test]
fn warnings_drop_only_the_unsupported_assignment() {
    let file = create(FileFormat::Xls).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let conflict = ("RuNs", RUNS);
    let other = ("value", "kept");
    for pairs in [[conflict, other], [other, conflict]] {
        let mut item = BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(Props::from_wire(pairs));
        assert_eq!(
            file.apply(&item).unwrap_err().code(),
            Code::UnsupportedProperty
        );
        let changed = file.apply_with(&item, &warn).unwrap();
        assert_eq!(changed.value().warnings[0].property_wire(), Some("RuNs"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file
                .batch_with(
                    std::slice::from_ref(&item),
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            assert_eq!(
                result
                    .file()
                    .get(CELL)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("kept")
            );
        }
    }
    for runs in [
        r##"[{"text":"one"},{"text":"two","color":"#123456"}]"##,
        r#"[{"text":"one"},{"text":"two","size":"11.01pt"}]"#,
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(Props::from_wire([("rUnS", runs), ("fill", "#FFFF00")]));
        let changed = file.apply_with(&item, &warn).unwrap();
        let warning = &changed.value().warnings[0];
        assert_eq!(warning.property_wire(), Some("rUnS"));
        assert!(warning.message().contains("text was not set"));
        assert!(warning.message().contains("run 2"));
        assert_eq!(value(changed.file(), CELL, "fill"), "#FFFF00");
    }
    for bad in ["[]", "bad", r#"[{"text":"foo","underline":"garbage"}]"#] {
        let mut item = BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(Props::from_wire([("runs", bad), other]));
        let err = file.apply_with(&item, &warn).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("runs"));
    }
}

#[test]
fn unavailable_run_properties_name_the_supplied_key() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .set(CELL, props! {Key::wire("runs")=>RUNS})
        .unwrap();
    for (key, val) in [
        ("font.Color", "#123456"),
        ("FontName", "a-font-name-longer-than-thirty-one-characters"),
        ("Size", "12.01pt"),
    ] {
        for pairs in [
            [(key, val), ("strike", "false")],
            [("strike", "false"), (key, val)],
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(RUN.into());
            item.props = Some(Props::from_wire(pairs));
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{key}");
            assert_eq!(err.property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let warn = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let result = file.batch_with(std::slice::from_ref(&item), &warn).unwrap();
                let litchi_ops::ItemResult::Applied(done) = &result.value()[0] else {
                    panic!("failed to set strike alongside {key}")
                };
                assert_eq!(done.warnings[0].property_wire(), Some(key));
                assert_eq!(value(result.file(), RUN, "strike"), "");
            }
        }
    }
}

#[test]
fn excel_implicit_prefix_round_trips_as_the_same_cell() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-metadata.xls"
    ))
    .unwrap();
    let cell = "/sheet[1]/A2";
    let runs = value(&file, cell, "runs");
    let array: serde_json::Value = serde_json::from_str(&runs).unwrap();
    assert_eq!(array[0]["text"], "RICH_TEXT_015 ");
    assert_eq!(array[1]["bold"], true);
    assert_eq!(array[3]["italic"], true);
    let pretty = serde_json::to_string_pretty(&array).unwrap();
    let before = file.to_bytes().unwrap();
    for json in [runs, pretty] {
        let same = file
            .set(cell, props! { Key::wire("runs") => json })
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), before);
    }
}

#[test]
fn replacement_runs_use_the_new_cell_font_in_either_order() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .set(CELL, props! {Key::wire("runs")=>RUNS})
        .unwrap();
    let runs = value(&file, CELL, "runs");
    let array = ("runs", runs.as_str());
    let bold = ("font.bold", "true");
    for pair in [[array, bold], [bold, array]] {
        let edit = file.set(CELL, Props::from_wire(pair)).unwrap();
        assert_eq!(value(&edit, "/Sheet1/A1/r[1]", "bold"), "true");
        assert_eq!(value(&edit, RUN, "underline"), "double");
        let repeat = edit.set(CELL, Props::from_wire(pair)).unwrap();
        assert_eq!(repeat.to_bytes().unwrap(), edit.to_bytes().unwrap());
    }
}

#[test]
fn dump_reserves_room_for_the_fresh_workbooks_fonts() {
    use litchi_xls::writer::book::{
        Book, Cell, Font, MAX_FONTS, RichText, Run, Sheet, Value, write,
    };

    let mut book = Book::default();
    let mut sheet = Sheet::new("Data");
    for font in 1..MAX_FONTS as u32 {
        book.styles.fonts.push(Font {
            name: format!("Family{font}"),
            ..Font::default()
        });
        sheet.cells.push(Cell {
            row: font - 1,
            column: 0,
            xf: 0,
            formula: None,
            value: Value::Text(RichText {
                text: format!("a{font}"),
                runs: vec![Run { start: 1, font }],
            }),
        });
    }
    book.sheets.push(sheet);
    let source = litchi_ops::open_bytes(write(&book).unwrap().package.to_bytes().unwrap()).unwrap();
    let dump = source.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("rich text"))
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(value(replay.file(), "/Data/A1/r[2]", "font"), "Family1");
    assert_eq!(value(replay.file(), "/Data/A509", "display"), "a509");
}
