//! Writer list markers and frame text in a reopened Word document.
#![cfg(feature = "odt")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_docx::{Package, list::ListMarker};

fn to_docx(source: &[u8]) -> Package {
    let result = convert(source, FileFormat::Docx, &Options::new()).unwrap();
    Package::from_bytes(&result.output).unwrap()
}

#[test]
fn docx_numbering_reproduces_writer_labels_without_prefixing_run_text() {
    let source = include_bytes!("../../../test-data/odf/odt/list-counters.fodt");
    let pkg = to_docx(source);
    let doc = pkg.document().unwrap();
    let items = doc.list_items().unwrap();
    let markers: Vec<_> = items
        .iter()
        .map(|i| match &i.marker {
            ListMarker::Text(text) => text.as_str(),
            _ => panic!("expected generated counter"),
        })
        .collect();
    assert_eq!(
        markers,
        [
            "I.", "(C)", "C.ii.", "C.ii.1:", "C.iv.", "(D)", "D.ii.", "I.1.", "(E)", "(C)", "6.",
            "V.", "V.1.", "VI.", "7.", "8."
        ]
    );
    assert_eq!(items[1].text, "Alpha");
    assert_eq!(items[10].text, "New style");
}

#[test]
fn docx_keeps_nested_caption_and_table_text_in_the_frame_story() {
    let pkg = to_docx(include_bytes!(
        "../../../test-data/odf/odt/frame-content.fodt"
    ));
    let text = pkg.document().unwrap().text().unwrap();
    assert!(
        text.contains("Before after\nNested caption\nNext line\nWest\tEast\nEnd of frame"),
        "{text:?}"
    );
    assert_eq!(text.matches("Nested caption").count(), 1);
}
