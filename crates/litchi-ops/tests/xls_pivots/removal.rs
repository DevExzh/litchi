//! XLS pivot removal must leave dependencies on other sheets intact.

use litchi_ops::{Code, File, Key, NewNode, Props};

const REPORT: &str = "/sheet[1]/pivottable[1]";
const SOURCE: &str = "/sheet[2]";

fn book() -> File {
    litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    ))
    .unwrap()
}

fn refused(file: &File, path: &str, expected: &[&str]) {
    let before = file.to_bytes().unwrap();
    let error = file.remove(path).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("Excel"), "{error}");
    assert!(error.to_string().contains(error.message()), "{error}");
    for part in expected {
        assert!(
            error.message().contains(part),
            "missing {part:?} in {error}"
        );
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn a_formula_on_another_sheet_blocks_pivot_removal() {
    let file = book()
        .set("/sheet[2]/J1", Props::from_wire([("formula", "1+1")]))
        .unwrap();
    refused(&file, REPORT, &["formula", "Sheet1", "J1"]);
}

#[test]
fn a_comment_drawing_on_another_sheet_blocks_pivot_removal() {
    let file = book()
        .add(
            SOURCE,
            NewNode::wire("comment")
                .prop(Key::wire("ref"), "H1")
                .prop(Key::wire("text"), "hi"),
        )
        .unwrap()
        .file;
    refused(&file, REPORT, &["comment", "Sheet1", "H1"]);
}

#[test]
fn a_defined_name_blocks_pivot_removal() {
    let file = book()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Totals")
                .prop(Key::wire("ref"), "Sheet2!A1:B2"),
        )
        .unwrap()
        .file;
    refused(&file, REPORT, &["defined name", "Totals"]);
}

#[test]
fn pivot_removal_names_the_rule_or_overlapping_merge() {
    let rule = book()
        .add(
            SOURCE,
            NewNode::wire("conditionalformatting")
                .prop(Key::wire("ref"), "H1:H3")
                .prop(Key::wire("type"), "duplicateValues")
                .prop(Key::wire("fill"), "FF0000"),
        )
        .unwrap()
        .file;
    refused(&rule, REPORT, &["conditional format", "Sheet1", "H1"]);
    let merged = book()
        .set("/sheet[1]/B3:C3", Props::from_wire([("merge", "true")]))
        .unwrap();
    refused(&merged, REPORT, &["merged", "Sheet2", "B3"]);
}

pub(super) fn two_view_workbook() -> Vec<u8> {
    let source = litchi_xls::Package::from_bytes(&book().to_bytes().unwrap()).unwrap();
    let mut edit = source.edit_pivot_views().unwrap();
    let mut table = edit.pivot_tables(0).unwrap()[0].clone();
    let view = &mut table.view;
    view.name = "Second".into();
    view.first_row += 10;
    view.last_row += 10;
    view.first_header_row += 10;
    view.first_data_row += 10;
    edit.add(0, table).unwrap();
    edit.commit().unwrap().package().to_bytes().unwrap()
}

#[test]
fn both_complete_pivots_explain_that_the_workbook_has_multiple_views() {
    let file = litchi_ops::open_bytes(two_view_workbook()).unwrap();
    assert_eq!(file.query("pivot[fieldCount=2]").unwrap().count(), 2);
    for path in [REPORT, "/sheet[1]/pivottable[2]"] {
        refused(&file, path, &["more than one pivot", "Sheet2"]);
    }
}
