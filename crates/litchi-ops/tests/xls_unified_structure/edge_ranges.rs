//! Stored axis inverses distinguish finite ranges from whole rows and columns.
use litchi_core::FileFormat;
use litchi_ops::{Key, NewNode, props};
use litchi_xls::{Package, cell_values::SemanticPatch};

fn book(range: &str, whole: &str) -> Package {
    let mut file = litchi_ops::create(FileFormat::Xls).unwrap();
    for node in [
        NewNode::wire("validation")
            .prop(Key::wire("type"), "whole")
            .prop(Key::wire("operator"), "greaterThan")
            .prop(Key::wire("formula1"), "0"),
        NewNode::wire("conditionalformatting")
            .prop(Key::wire("type"), "expression")
            .prop(Key::wire("formula"), "TRUE")
            .prop(Key::wire("fill"), "FF0000"),
        NewNode::wire("hyperlink")
            .prop(Key::wire("url"), "https://example.com/")
            .prop(Key::wire("tooltip"), "Open"),
    ] {
        file = file
            .add("/Sheet1", node.prop(Key::wire("ref"), range))
            .unwrap()
            .file;
    }
    let absolute = range
        .split(':')
        .map(|cell| {
            let (column, row) = cell.split_at(cell.find(|c: char| c.is_ascii_digit()).unwrap());
            format!("${column}${row}")
        })
        .collect::<Vec<_>>()
        .join(":");
    file = file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Data")
                .prop(Key::wire("ref"), format!("Sheet1!{absolute}")),
        )
        .unwrap()
        .file;
    file = file
        .set("/Sheet1", props! {Key::wire("printArea")=>range})
        .unwrap();
    file = file
        .set(
            "/Sheet1/M8",
            props! {Key::wire("formula")=>format!("SUM({range})+SUM({whole})")},
        )
        .unwrap();
    // Keep the active selection at F10, outside the deleted header.
    let mut bytes = file.to_bytes().unwrap();
    let i = bytes
        .windows(4)
        .position(|w| w == [0x1d, 0, 15, 0])
        .unwrap()
        + 5;
    bytes[i..i + 14].copy_from_slice(&[9, 0, 5, 0, 0, 0, 1, 0, 9, 0, 9, 0, 5, 5]);
    Package::from_bytes(&bytes).unwrap()
}

fn assert_round_trip(source: &Package, rows: bool, insert: bool, at: u16, expected: [u16; 4]) {
    let mut edit = source.edit().unwrap();
    match (rows, insert) {
        (true, true) => edit.insert_rows(0, at, 1),
        (true, false) => edit.delete_rows(0, at, 1),
        (false, true) => edit.insert_columns(0, at as u8, 1),
        (false, false) => edit.delete_columns(0, at as u8, 1),
    }
    .unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    let bytes = expected.map(u16::to_le_bytes).concat();
    // Two names, a validation, the conditional format and its bound,
    // the hyperlink and its tooltip all use the same coordinates.
    let cells = after.cell_values().unwrap();
    let count = cells
        .workbook_stream()
        .windows(8)
        .filter(|w| *w == bytes)
        .count();
    assert_eq!(count, 7, "ranges for {expected:?}");
    let mut relative = expected;
    relative[2] |= 0xc000;
    relative[3] |= 0xc000;
    let formula = relative.map(u16::to_le_bytes).concat();
    assert!(cells.workbook_stream().windows(8).any(|w| w == formula));
    let wire = commit
        .patch()
        .inverse()
        .semantic()
        .to_deterministic_json()
        .unwrap();
    let inverse = SemanticPatch::from_deterministic_json(&wire).unwrap();
    // A fresh command must not consume the stored inverse's range choices.
    if !insert {
        let mut fresh = after.edit().unwrap();
        if rows {
            fresh.insert_rows(0, 0, 1)
        } else {
            fresh.insert_columns(0, 0, 1)
        }
        .unwrap();
        let inserted = fresh.commit().unwrap();
        let values = inserted.package().cell_values().unwrap();
        assert_eq!(
            values
                .workbook_stream()
                .windows(8)
                .filter(|w| *w == bytes)
                .count(),
            7
        );
    }
    let undone = after.apply_semantic(&inverse).unwrap();
    let redo = undone
        .package()
        .apply_semantic(undone.patch().inverse().semantic())
        .unwrap();
    assert!(redo.package().cell_values().unwrap().workbook_stream() == cells.workbook_stream());
    assert!(
        undone.package().cell_values().unwrap().workbook_stream()
            == source.cell_values().unwrap().workbook_stream()
    );
}

#[test]
fn deleting_a_heading_makes_only_the_finite_references_whole() {
    assert_round_trip(
        &book("N2:O65536", "N1:O65536"),
        true,
        false,
        0,
        [0, 65535, 13, 14],
    );
    assert_round_trip(
        &book("B14:IV15", "A14:IV15"),
        false,
        false,
        0,
        [13, 14, 0, 255],
    );
}

#[test]
fn inserting_lines_can_take_finite_references_to_the_edge() {
    for (rows, range, whole, end) in [
        (true, "N65533:O65535", "N1:O65536", 65535),
        (false, "IS14:IU15", "A14:IV15", 255),
    ] {
        let package = book(range, whole);
        for (at, first) in [(50, end - 2), (end - 2, end - 3)] {
            let expected = if rows {
                [first, end, 13, 14]
            } else {
                [13, 14, first, end]
            };
            assert_round_trip(&package, rows, true, at, expected);
        }
    }
}

#[test]
fn insertion_that_completes_an_axis_can_be_reversed() {
    assert_round_trip(
        &book("N1:O65535", "N1:O65536"),
        true,
        true,
        50,
        [0, 65535, 13, 14],
    );
    assert_round_trip(
        &book("A14:IU15", "A14:IV15"),
        false,
        true,
        50,
        [13, 14, 0, 255],
    );
}

#[test]
fn insertion_can_leave_just_one_line_of_an_anchored_area() {
    assert_round_trip(
        &book("N65535:O65536", "N1:O65536"),
        true,
        true,
        50,
        [65535, 65535, 13, 14],
    );
    assert_round_trip(
        &book("IU14:IV15", "A14:IV15"),
        false,
        true,
        50,
        [13, 14, 255, 255],
    );
}

#[test]
fn inverse_checks_the_range_before_changing_an_existing_whole_axis() {
    let source = book("N2:O65536", "N1:O65536");
    let mut edit = source.edit().unwrap();
    edit.delete_rows(0, 0, 1).unwrap();
    let commit = edit.commit().unwrap();
    let inverse = commit.patch().inverse();
    let other = book("P1:Q65536", "N1:O65536");
    let error = other.apply_semantic(inverse.semantic()).unwrap_err();
    assert!(
        error.to_string().contains("worksheet edge range"),
        "{error}"
    );
}
