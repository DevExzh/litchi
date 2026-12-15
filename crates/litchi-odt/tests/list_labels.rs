use litchi_core::TextOutputOptions;
use litchi_odt::{Package, SourceBackedDocument, flat::Document};

const COUNTERS: &[u8] = include_bytes!("../../../test-data/odf/odt/list-counters.fodt");

// Writer's UTF-8 export, with list indentation removed.
const EXPECTED: &str = "I. Heading\nHeader\n(C) Alpha\nMore\nC.ii. Child\nC.ii.1: Grandchild\nC.iv. Fourth\n(D) Beta\nD.ii. Reset\nI.1. Subheading\n(E) Resume\n(C) Restart\n6. New style\nV. Chapter\nV.1. Section\nTitle\nVI. Last chapter\n7. Seven\n8. Eight";

#[test]
fn writer_numbering_survives_packaging_and_sequential_output() {
    let flat = Document::from_bytes(COUNTERS).unwrap();
    assert_eq!(flat.text().unwrap(), EXPECTED);
    let labels = flat.list_labels().unwrap();
    assert_eq!(labels.len(), 16);
    assert_eq!(labels[1].block_index, 2);
    assert_eq!(labels[3].level, 3);
    assert_eq!(labels[3].text, "C.ii.1:");
    let doc = flat.to_package().unwrap().document().unwrap();
    assert_eq!(doc.text().unwrap(), EXPECTED);
    assert_eq!(doc.list_labels().unwrap(), labels);
    let mut text = Vec::new();
    doc.write_text_to(&mut text, TextOutputOptions::default())
        .unwrap();
    assert_eq!(text, EXPECTED.as_bytes());
}

#[test]
fn cross_style_continuation_uses_the_same_counter() {
    let flat = Document::open(
        "../../test-data/libreoffice-core/xmloff/qa/unit/data/differentListStylesInOneList.fodt",
    )
    .unwrap();
    assert_eq!(
        flat.text().unwrap(),
        "1. Item1 (ListStyleOne)\n\n2. Item2 (ListStyleOne)\n\n3. Item3 (ListStyleAnother)\n\n4. Item4 (ListStyleOne)"
    );
}

#[test]
fn positional_reader_preserves_bullets_and_named_styles() {
    let path = "../../test-data/odf/corpus/writer-definition-lists.odt";
    let doc = Package::open(path).unwrap().document().unwrap();
    let source = SourceBackedDocument::open(path).unwrap();
    assert_eq!(doc.list_labels().unwrap(), source.list_labels().unwrap());
    assert!(source.list_labels().unwrap()[0].bullet);
    let text = doc.text().unwrap();
    assert!(
        text.contains("• liste 1\n• liste 2\n\n1. nummer 1\n2. nummer 2"),
        "{text}"
    );
    let mut output = Vec::new();
    source
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap();
    assert_eq!(output, text.as_bytes());
    for _ in 0..3 {
        assert_eq!(source.text().unwrap(), text);
    }
}
