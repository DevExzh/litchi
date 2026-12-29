//! Worksheet ListObjects in new and Excel-authored BIFF8 workbooks.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const TABLE: &str = "/Sheet1/table[1]";
const REAL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xls");

fn get(f: &File, path: &str, key: &str) -> String {
    f.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}
fn add() -> NewNode<'static> {
    NewNode::wire("listobject")
        .prop(Key::wire("range"), "A1:B4")
        .prop(Key::wire("name"), "Sales")
        .prop(Key::wire("columns"), "Product,Cost")
}
#[test]
fn create_edit_reopen_replay_and_unlist() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add())
        .unwrap();
    for order in [
        [("showTotals", "true"), ("ref", "A1:B8")],
        [("ref", "A1:B8"), ("showTotals", "true")],
    ] {
        let edited = file.set(TABLE, Props::from_wire(order)).unwrap();
        let edited = edited
            .set(
                TABLE,
                Props::from_wire([
                    ("columns", "Item,Amount"),
                    ("bandRows", "false"),
                    ("firstColumn", "true"),
                    ("autoFilter", "false"),
                ]),
            )
            .unwrap();
        let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(get(&reopened, TABLE, "ref"), "A1:B8");
        assert_eq!(
            reopened
                .get("/Sheet1/B1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Amount"
        );
        let dump = reopened.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for key in [
                "name",
                "columns",
                "ref",
                "totalRow",
                "bandedRows",
                "firstCol",
                "autoFilter",
            ] {
                assert_eq!(
                    get(commit.file(), TABLE, key),
                    get(&reopened, TABLE, key),
                    "{key}"
                );
            }
        }
        let plain = reopened.remove(TABLE).unwrap();
        assert_eq!(
            plain
                .get("/Sheet1/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Item"
        );
        assert!(plain.get(TABLE).is_err());
    }
}

#[test]
fn real_table_preserves_identical_values_and_undo() {
    let file = open_bytes(REAL.to_vec()).unwrap();
    for p in file.get(TABLE).unwrap().view().format().unwrap() {
        let equal = file
            .set(TABLE, Props::from_wire([(p.key(), p.to_string())]))
            .unwrap();
        assert_eq!(equal.to_bytes().unwrap().as_slice(), REAL, "{}", p.key());
    }
    let commit = file
        .edit(|e| {
            e.set(
                TABLE,
                Props::from_wire([
                    ("displayName", "Orders"),
                    ("style", "TableStyleDark3"),
                    ("lastCol", "true"),
                ]),
            )?;
            e.add(
                "/Sheet1",
                NewNode::wire("table").prop(Key::wire("ref"), "H2:I6"),
            )?;
            e.remove("/table[@name=Orders]")
        })
        .unwrap();
    assert_eq!(get(commit.file(), TABLE, "ref"), "H2:I6");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            .as_slice(),
        REAL
    );
}

#[test]
fn contradictory_or_unsafe_edits_are_atomic() {
    let book = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add())
        .unwrap();
    for pair in [
        [("bandrows", "true"), ("bandedRows", "false")],
        [("bandedRows", "false"), ("bandrows", "true")],
    ] {
        assert_eq!(
            book.set(TABLE, Props::from_wire(pair)).unwrap_err().code(),
            Code::InvalidArgument
        );
    }
    for pair in [
        [("headerRow", "false"), ("autoFilter", "true")],
        [("autoFilter", "true"), ("headerRow", "false")],
    ] {
        let e = book.set(TABLE, Props::from_wire(pair)).unwrap_err();
        assert_eq!(e.property_wire(), Some("autoFilter"));
        assert_eq!(e.code(), Code::UnsupportedProperty);
    }
    assert!(
        book.add(
            "/Sheet1",
            NewNode::wire("table").prop(Key::wire("ref"), "B2:C5")
        )
        .is_err()
    );
    assert!(book.set(TABLE, Props::from_wire([("name", "A1")])).is_err());
    assert_eq!(get(&book, TABLE, "name"), "Sales");
}

#[test]
fn ordinary_table_ranges_follow_rows_and_whole_column_shifts() {
    use litchi_ops::Placement;
    let file = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add())
        .unwrap()
        .file;
    for (axis, range) in [("row", "A2:B5"), ("col", "B1:C4")] {
        let moved = file
            .add("/Sheet1", NewNode::wire(axis).at(Placement::Start))
            .unwrap();
        assert_eq!(get(&moved, TABLE, "ref"), range);
        let path = if axis == "row" {
            "/Sheet1/row[1]"
        } else {
            "/Sheet1/col[A]"
        };
        let restored = moved.remove(path).unwrap();
        assert_eq!(get(&restored, TABLE, "ref"), "A1:B4");
    }
    let edit = file
        .edit(|e| {
            e.add(
                "/Sheet1",
                NewNode::wire("row").at(Placement::before("/Sheet1/row[3]").unwrap()),
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(get(edit.file(), TABLE, "ref"), "A1:B5");
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let smaller = edit.file().remove("/Sheet1/row[3]").unwrap();
    assert_eq!(get(&smaller, TABLE, "ref"), "A1:B4");
    let split = file
        .add(
            "/Sheet1",
            NewNode::wire("col").at(Placement::before("/Sheet1/col[B]").unwrap()),
        )
        .unwrap_err();
    assert!(split.message().contains("Sales"), "{split}");
}

#[test]
fn shifting_a_complete_table_band_moves_both_corners() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add())
        .unwrap()
        .file;
    let shifted = file
        .add(
            "/Sheet1/A1:B1",
            NewNode::wire("cell").prop(Key::wire("shift"), "down"),
        )
        .unwrap();
    assert_eq!(get(&shifted, TABLE, "ref"), "A2:B5");
    assert!(
        file.add(
            "/Sheet1/A1",
            NewNode::wire("cell").prop(Key::wire("shift"), "down")
        )
        .is_err()
    );
}

#[test]
fn showing_headers_respects_an_explicit_filter_setting_in_either_order() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add())
        .unwrap();
    let hidden = file
        .set(TABLE, Props::from_wire([("headerRow", "false")]))
        .unwrap();
    assert_eq!(get(&hidden, TABLE, "autoFilter"), "false");
    let visible = hidden
        .set(TABLE, Props::from_wire([("headerRow", "true")]))
        .unwrap();
    assert_eq!(get(&visible, TABLE, "autoFilter"), "true");
    for fields in [
        [("showHeader", "true"), ("autoFilter", "false")],
        [("autoFilter", "false"), ("showHeader", "true")],
    ] {
        let shown = hidden.set(TABLE, Props::from_wire(fields)).unwrap();
        assert_eq!(get(&shown, TABLE, "headerRow"), "true");
        assert_eq!(get(&shown, TABLE, "autoFilter"), "false");
    }
}

#[test]
fn an_empty_excel_style_is_preserved_and_can_be_restored() {
    let book = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/ConditionalFormattingSamples.xls"
    ))
    .unwrap();
    let table = "/table[@name=Table1]";
    let empty = get(&book, table, "style");
    assert!(empty.is_empty());
    let equal = book
        .set(table, Props::from_wire([("style", empty)]))
        .unwrap();
    assert_eq!(equal.to_bytes().unwrap(), book.to_bytes().unwrap());
    let styled = book
        .set(table, Props::from_wire([("style", "TableStyleLight5")]))
        .unwrap();
    let restored = styled
        .set(table, Props::from_wire([("style", "none")]))
        .unwrap();
    assert_eq!(get(&restored, table, "style"), "");
    assert_eq!(
        get(&restored, "/table[@name=Table6]", "style"),
        "TableStyleMedium9"
    );
}

#[test]
fn resolve_custom_style_using_the_workbook_spelling() {
    use litchi_xls::{Builder, TableStyle, writer::CustomTableStyles};
    let mut writer = Builder::new();
    let style = TableStyle::try_new("SalesStyle", true, false, vec![]).unwrap();
    writer
        .set_custom_table_styles(
            CustomTableStyles::try_from_styles(
                vec![],
                "SalesStyle",
                "PivotStyleLight16",
                vec![style],
            )
            .unwrap(),
        )
        .unwrap();
    writer.add_worksheet("Sheet1").unwrap();
    let book = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    let edited = book
        .add("/Sheet1", add().prop(Key::wire("tableStyle"), "salesstyle"))
        .unwrap();
    assert_eq!(get(&edited, TABLE, "style"), "SalesStyle");
}

#[test]
fn table_shift_requires_the_whole_width_and_preserves_totals() {
    use litchi_ops::Placement;
    let file = create(FileFormat::Xls)
        .unwrap()
        .add("/Sheet1", add().prop(Key::wire("totalRow"), true))
        .unwrap()
        .file;
    let moved = file
        .add(
            "/Sheet1/A3:B3",
            NewNode::wire("cell").prop(Key::wire("shift"), "down"),
        )
        .unwrap();
    assert_eq!(get(&moved, TABLE, "ref"), "A1:B6");
    let with_total = file
        .set("/Sheet1/B5", Props::from_wire([("formula", "SUM(B2:B4)")]))
        .unwrap();
    let e = with_total
        .add("/Sheet1", NewNode::wire("row").at(Placement::Start))
        .unwrap_err();
    assert!(e.message().contains("Sales"), "{e}");
    assert!(file.remove("/Sheet1/row[5]").is_err());
}
