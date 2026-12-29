//! Row, column and name edits keep pivot tables on their data or are refused.

use litchi_core::Position;
use litchi_ops::{Code, File, Key, NewNode, Placement, Props};

const REPORT: &str = "/sheet[1]/pivottable[1]";

fn open(name: &str) -> File {
    litchi_ops::open(format!(
        "{}/../../test-data/{name}",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap()
}

/// The source is Sheet1!B4:C18 and the report E8:F13 of the same sheet.
pub(super) fn grouped() -> File {
    open("libreoffice-core/sc/qa/unit/data/xls/pivottable_number_grouping.xls")
}

fn property(file: &File, path: &str, key: &str) -> String {
    let node = file.get(path).unwrap();
    let mut props = node.view().format().unwrap();
    props
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
        .unwrap()
}

pub(super) fn place(file: &File) -> (String, String) {
    (
        property(file, REPORT, "source"),
        property(file, REPORT, "ref"),
    )
}

pub(super) fn at(node: NewNode<'static>, index: usize) -> NewNode<'static> {
    node.at(Placement::Position(Position::new(index)))
}

pub(super) fn insert(file: &File, axis: &'static str, index: usize) -> litchi_ops::Result<File> {
    file.add("/sheet[1]", at(NewNode::wire(axis), index))
        .map(|added| added.file)
}

#[test]
fn a_pivot_and_its_source_move_with_inserted_and_removed_rows_and_columns() {
    let file = grouped();
    let original = file.to_bytes().unwrap();
    assert_eq!(place(&file), ("Sheet1!B4:C18".into(), "E8:F13".into()));
    for (axis, index, source, location) in [
        ("row", 0, "Sheet1!B5:C19", "E9:F14"),
        ("row", 5, "Sheet1!B4:C19", "E9:F14"),
        ("row", 7, "Sheet1!B4:C19", "E9:F14"),
        ("row", 13, "Sheet1!B4:C19", "E8:F13"),
        ("row", 18, "Sheet1!B4:C18", "E8:F13"),
        ("column", 0, "Sheet1!C4:D18", "F8:G13"),
        ("column", 3, "Sheet1!B4:C18", "F8:G13"),
        ("column", 6, "Sheet1!B4:C18", "E8:F13"),
    ] {
        let moved = insert(&file, axis, index).unwrap();
        assert_eq!(
            place(&moved),
            (source.into(), location.into()),
            "{axis} {index}"
        );
        let path = format!(
            "/sheet[1]/{}[{}]",
            if axis == "row" { "row" } else { "col" },
            index + 1
        );
        let back = moved.remove(path.as_str()).unwrap();
        assert_eq!(place(&back), place(&file), "{path}");
    }
    let edit = file
        .edit(|tx| tx.add("/sheet[1]", at(NewNode::wire("row"), 0)))
        .unwrap();
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == original);
}

#[test]
fn an_insertion_inside_a_pivot_or_between_its_fields_is_refused_by_name() {
    let file = grouped();
    for (axis, index, name) in [
        ("row", 8, "PivotTable3"),
        ("row", 12, "PivotTable3"),
        ("column", 5, "PivotTable3"),
        ("column", 2, "Sheet1"),
    ] {
        let error = insert(&file, axis, index).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{axis} {index}");
        assert!(error.message().contains(name), "{error}");
        assert!(error.message().contains("pivot"), "{error}");
    }
}

#[test]
fn the_report_filters_above_a_pivot_belong_to_it() {
    // Two filters lie in rows 7 and 8 above the report at A10.
    let file = open("libreoffice-core/sc/qa/unit/data/xls/pivottable_dates_grouping.xls");
    let path = "/sheet[2]/pivottable[1]";
    let add = |index| {
        file.add("/sheet[2]", at(NewNode::wire("row"), index))
            .map(|added| added.file)
    };
    assert_eq!(property(&file, path, "ref"), "A10:D254");
    // The drop-down objects of the filters already prevent moving the sheet.
    assert!(add(6).is_err());
    for index in [7, 8, 9] {
        let error = add(index).unwrap_err();
        assert!(error.message().contains("PivotTable1"), "{error}");
    }
}

#[test]
fn a_source_moves_when_its_pivot_is_on_another_sheet() {
    let file = open("libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls");
    assert_eq!(place(&file), ("Sheet1!C1:D4".into(), "A3:B6".into()));
    for (axis, index, source) in [
        ("row", 0, "Sheet1!C2:D5"),
        ("row", 2, "Sheet1!C1:D5"),
        ("column", 1, "Sheet1!D1:E4"),
    ] {
        let moved = file
            .add("/sheet[2]", at(NewNode::wire(axis), index))
            .unwrap()
            .file;
        assert_eq!(place(&moved), (source.into(), "A3:B6".into()));
    }
    assert_eq!(
        place(&insert(&file, "row", 0).unwrap()),
        ("Sheet1!C1:D4".into(), "A4:B7".into())
    );
}

#[test]
fn renaming_the_source_sheet_updates_the_pivot_and_its_stored_inverse() {
    use litchi_xls::{Package, cell_values::SemanticPatch};
    let file = grouped();
    let source = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    for name in ["Sales", "Q4 Net", "O'Brien", "合同"] {
        let renamed = file
            .set("/sheet[1]", Props::from_wire([("name", name)]))
            .unwrap();
        let text = property(&renamed, REPORT, "source");
        assert!(text.ends_with("!B4:C18"), "{text}");
        assert!(text.contains(&name.replace('\'', "''")), "{text}");
        let mut edit = source.edit().unwrap();
        edit.rename_sheet(0usize, name).unwrap();
        let result = edit.commit().unwrap();
        let stored = |p: &SemanticPatch| {
            SemanticPatch::from_deterministic_json(&p.to_deterministic_json().unwrap()).unwrap()
        };
        let undone = result
            .package()
            .apply_semantic(&stored(result.patch().inverse().semantic()))
            .unwrap();
        assert!(
            undone.package().cell_values().unwrap().workbook_stream()
                == source.cell_values().unwrap().workbook_stream(),
            "{name}"
        );
        let redone = source
            .apply_semantic(&stored(result.patch().semantic()))
            .unwrap();
        assert!(
            redone.package().cell_values().unwrap().workbook_stream()
                == result.package().cell_values().unwrap().workbook_stream(),
            "{name}"
        );
    }
}

#[test]
fn a_name_that_feeds_a_pivot_cannot_be_renamed_moved_or_removed() {
    let file = open("microsoft-office/excel/excel-pivot-controls.xls");
    let file = file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Table9")
                .prop(Key::wire("ref"), "Sheet1!$A$1:$B$4"),
        )
        .unwrap()
        .file;
    // Excel made the pivot from a worksheet table. Point it at the name.
    let mut bytes = file.to_bytes().unwrap();
    let at = bytes
        .windows(11)
        .position(|b| b == b"\x06\x00\x00Table1\x00\x00")
        .unwrap();
    bytes[at + 8] = b'9';
    let file = litchi_ops::open_bytes(bytes).unwrap();
    for (key, value) in [("NaMe", "Other"), ("ScOpE", "Sheet1")] {
        let error = file
            .set("/namedrange[1]", Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains("pivot"), "{error}");
    }
    let error = file.remove("/namedrange[1]").unwrap_err();
    assert!(error.message().contains("pivot"), "{error}");
    file.set(
        "/namedrange[1]",
        Props::from_wire([("name", "TABLE9"), ("comment", "kept")]),
    )
    .unwrap();
}

#[test]
fn a_table_that_feeds_a_pivot_is_not_left_behind_by_its_rows() {
    // Table1 is Sheet1!A1:F9 and the source of the pivot on Sheet2.
    let file = open("microsoft-office/excel/excel-pivot-controls.xls");
    let add = |axis, index| file.add("/sheet[3]", at(NewNode::wire(axis), index));
    for (axis, index) in [("row", 0), ("row", 4), ("column", 2)] {
        let error = add(axis, index).unwrap_err();
        assert!(error.message().contains("pivot"), "{error}");
        assert!(error.message().contains("Table1"), "{error}");
        assert!(error.message().contains("Sheet1"), "{error}");
    }
    add("row", 9).unwrap();
}

#[test]
fn consolidation_sources_of_a_worksheet_do_not_block_row_edits() {
    // Sheet 4 consolidates Source_A_015!A1:B3, which is sheet 2.
    let file = open("microsoft-office/excel/excel-metadata.xls");
    for axis in ["row", "column"] {
        file.add("/sheet[2]", at(NewNode::wire(axis), 1)).unwrap();
    }
}
