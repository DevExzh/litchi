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

fn refused(file: &File) {
    let before = file.to_bytes().unwrap();
    let error = file.remove(REPORT).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn a_formula_on_another_sheet_blocks_pivot_removal() {
    let file = book()
        .set("/sheet[2]/J1", Props::from_wire([("formula", "1+1")]))
        .unwrap();
    refused(&file);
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
    refused(&file);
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
    refused(&file);
}
