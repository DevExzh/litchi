//! Cell and worksheet edits around BIFF8 ListObjects.
#![cfg(feature = "xls")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const TABLE: &str = "/Sheet1/table[1]";

fn book() -> File {
    create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B4")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("columns"), "Item,Qty"),
        )
        .unwrap()
        .file
}

fn read(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn a_defined_name_cannot_shadow_a_table() {
    let file = book();
    assert_eq!(read(&file, TABLE, "name"), "Sales");
    let name = |s: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("NaMe"), s)
            .prop(Key::wire("ref"), "Sheet1!$A$1")
    };
    let e = file.add("/", name("sales")).unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("NaMe"));
    let file = file.add("/", name("Other")).unwrap();
    let e = file
        .set("/namedrange[1]", Props::from_wire([("NaMe", "SALES")]))
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("NaMe"));
}

#[test]
fn numeric_cells_become_text_when_the_table_is_created() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .import(
            "/Sheet1",
            b"2020,2021\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    for explicit in [false, true] {
        let mut add = NewNode::wire("table").prop(Key::wire("ref"), "A1:B3");
        if explicit {
            add = add.prop(Key::wire("columns"), "2020,2021");
        }
        let result = file.file().add("/Sheet1", add).unwrap();
        assert_eq!(read(&result, TABLE, "columns"), "2020,2021");
        assert_eq!(read(&result, "/Sheet1/B1", "type"), "SharedString");
    }
}

#[test]
fn overlapping_sheet_filter_does_not_break_replay() {
    let src =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xls");
    let package = litchi_xls::Package::from_bytes(src).unwrap();
    // Reproduce an older workbook where the sheet filter was installed first.
    let table = &package
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap()
        .list_objects()[0];
    let mut edit = package.edit_sheet_features().unwrap();
    edit.change_table(1, Some(table), None).unwrap();
    edit.set_auto_filter(1, Some(litchi_xls::sheet_features::Area::new(0, 0, 4, 4)))
        .unwrap();
    edit.change_table(1, None, Some(table)).unwrap();
    let book = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(read(replay.file(), "/sheet[2]", "autoFilter"), "A1:E5");
    }
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("table") && e.message().contains("filter"))
    );
}

#[test]
fn sheet_filter_cannot_cover_an_existing_table() {
    let file = book();
    let e = file
        .set("/Sheet1", Props::from_wire([("autoFilter", "A1:C5")]))
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("autoFilter"));
    let e = file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(Key::wire("range"), "A1:B4"),
        )
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("range"));
}

#[test]
fn header_writes_update_the_column_and_undo() {
    let file = book();
    for value in ["Menge", "5"] {
        let commit = file
            .edit(|e| e.set("/Sheet1/B1", Props::from_wire([("value", value)])))
            .unwrap();
        let result = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(read(&result, TABLE, "columns"), format!("Item,{value}"));
        assert_eq!(read(&result, "/Sheet1/B1", "type"), "SharedString");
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
    }
}

#[test]
fn headers_reject_duplicate_empty_and_formula_cells() {
    let file = book();
    for (key, v, msg) in [
        (
            "VaLuE",
            "item",
            "another column of the table already has this name",
        ),
        ("value", "", "a table heading cannot be empty"),
        (
            "foRmula",
            "1+1",
            "a table heading is text and cannot hold a formula",
        ),
    ] {
        let e = file
            .set("/Sheet1/B1", Props::from_wire([(key, v)]))
            .unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedProperty);
        assert_eq!(e.property_wire(), Some(key));
        assert!(e.message().contains(msg), "{e}");
    }
    assert!(file.remove("/Sheet1/B1").is_err());
}

#[test]
fn find_import_and_batch_follow_table_headers() {
    let file = book();
    let renamed = file
        .set(
            "/",
            Props::from_wire([("find", "Qty"), ("replace", "Menge")]),
        )
        .unwrap();
    assert_eq!(read(&renamed, TABLE, "columns"), "Item,Menge");
    let imported = file
        .import(
            "/Sheet1",
            b"Year,2025\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    assert_eq!(read(imported.file(), TABLE, "columns"), "Year,2025");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items=litchi_ops::batch::from_bytes(br#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Part"}},{"command":"set","path":"/Sheet1/B1","props":{"value":5}}]"#,&Default::default()).unwrap();
        let result = file.batch(items, mode).unwrap();
        assert_eq!(read(result.file(), TABLE, "columns"), "Part,5");
    }
}

#[test]
fn headers_follow_text_runs_and_reject_a_late_duplicate_in_a_batch() {
    let f = book();
    let runs = r#"[{"text":"Me","bold":true},{"text":"nge","italic":true}]"#;
    let rich = f
        .set("/Sheet1/B1", Props::from_wire([("runs", runs)]))
        .unwrap();
    assert_eq!(read(&rich, TABLE, "columns"), "Item,Menge");
    let changed = rich
        .set("/Sheet1/B1/run[1]", Props::from_wire([("text", "Ra")]))
        .unwrap();
    assert_eq!(read(&changed, TABLE, "columns"), "Item,Range");
    let batch=litchi_ops::batch::from_bytes(br#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Price"}},{"command":"set","path":"/Sheet1/B1","props":{"value":"price"}}]"#,&Default::default()).unwrap();
    let error = f.batch(&batch, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    let best = f.batch(&batch, BatchMode::BestEffort).unwrap();
    assert_eq!(read(best.file(), TABLE, "columns"), "Price,Qty");
    assert_eq!(read(&f, TABLE, "columns"), "Item,Qty");
}

#[test]
fn totals_do_not_take_over_a_populated_row() {
    let file = book()
        .set("/Sheet1/B4", Props::from_wire([("value", "42")]))
        .unwrap();
    for fields in [
        [("ref", "A1:B4"), ("showTotals", "true")],
        [("showTotals", "true"), ("ref", "A1:B4")],
    ] {
        let e = file.set(TABLE, Props::from_wire(fields)).unwrap_err();
        assert_eq!(e.property_wire(), Some("showTotals"));
    }
}
