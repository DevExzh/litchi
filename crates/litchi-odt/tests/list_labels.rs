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

#[test]
fn writer_letter_rollover_and_sync_are_distinct() {
    for (sync, third) in [("false", "(AB)"), ("true", "(BB)")] {
        let source = std::str::from_utf8(COUNTERS).unwrap().replace(
            "text:start-value=\"3\"",
            &format!("text:start-value=\"26\" style:num-letter-sync=\"{sync}\""),
        );
        let labels = Document::from_bytes(source.as_bytes())
            .unwrap()
            .list_labels()
            .unwrap();
        assert_eq!(labels[1].text, "(Z)");
        assert_eq!(labels[5].text, "(AA)");
        assert_eq!(labels[8].text, third);
    }
}

#[test]
fn automatic_style_can_cancel_heading_numbering_and_writer_can_select_one_level() {
    let source = std::str::from_utf8(COUNTERS).unwrap()
        .replace("<office:body>", r#"<office:automatic-styles><style:style style:name="Plain" style:family="paragraph" style:list-style-name=""/></office:automatic-styles><office:body>"#)
        .replace("<text:h text:outline-level=\"1\">Heading", r#"<text:h text:outline-level="1" text:style-name="Plain">Plain</text:h><text:h text:outline-level="1">Heading"#)
        .replace("style:num-format=\"i\"", r#"style:num-format="i" loext:num-list-format="%2%.""#)
        .replace("<office:document ", r#"<office:document xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "#);
    for variant in [
        source.clone(),
        source
            .replace("text:", "t:")
            .replace("xmlns:text=", "xmlns:t=")
            .replace("xmlns:t:1.0", "xmlns:text:1.0"),
    ] {
        let doc = Document::from_bytes(variant.as_bytes()).unwrap();
        let text = doc.text().unwrap();
        assert!(text.starts_with("Plain\nI. Heading"), "{text}");
        assert!(
            text.contains("More\nii. Child\nC.ii.1: Grandchild\niv. Fourth"),
            "{text}"
        );
    }
}
