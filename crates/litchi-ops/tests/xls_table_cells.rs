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
