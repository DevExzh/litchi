//! A paragraph's properties are those of its paragraph mark ([MS-DOC]
//! 2.4.6.1). In a fast-saved file the paragraph's text and its mark can lie
//! in pieces whose runs or piece modifiers differ; the mark's apply.

use std::path::Path;

use litchi_doc::Package;

fn paragraph_properties(name: &str, prefix: &str) -> litchi_doc::parts::pap::ParagraphProperties {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    let package = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let paragraphs = package.document().paragraphs().unwrap();
    let matching: Vec<_> = paragraphs
        .iter()
        .filter(|paragraph| paragraph.text().unwrap().starts_with(prefix))
        .collect();
    assert_eq!(matching.len(), 1, "{prefix}");
    matching[0].properties().clone()
}

#[test]
fn a_fast_saved_word97_paragraph_takes_the_indent_of_its_marks_piece() {
    // The question's text piece keeps the earlier 1440 left indent; the
    // piece holding its mark sets it to 0.
    let properties = paragraph_properties("522584.doc", "Does this plan include efforts");
    assert_eq!(properties.indent_left, Some(0));
    let properties = paragraph_properties("522584.doc", "Does the plan address the following");
    assert_eq!(properties.indent_left, Some(0));
}

#[test]
fn a_fast_saved_word6_paragraph_takes_the_hanging_indent_of_its_mark() {
    // Only the piece holding the mark carries the hanging indent.
    let properties = paragraph_properties("621978.doc", "\t3) \tIs there proper identification");
    assert_eq!(properties.indent_left, Some(1260));
    assert_eq!(properties.indent_first_line, Some(-1260));
    assert_eq!(properties.indent_right, Some(-144));
}

#[test]
fn a_fast_saved_word95_table_layout_follows_the_paragraph_marks() {
    // Pieces 47 and 53 of this fast-saved file both hold one paragraph's
    // mark; the mark's in-table flag groups the rows into four tables of
    // 14, 9, 9 and 8 rows, as Word and LibreOffice show them.
    let path =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/govdocs1/doc/072692.doc");
    let package = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let tables = package.document().tables().unwrap();
    let rows: Vec<usize> = tables
        .iter()
        .map(|table| table.rows().unwrap().len())
        .collect();
    assert_eq!(rows, [14, 9, 9, 8]);
}
