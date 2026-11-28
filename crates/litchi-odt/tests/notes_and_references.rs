//! Footnote citations, note bodies and character references in text.
//!
//! A note citation (`text:note-citation`) is an inline marker: it stays out
//! of the paragraph text, so it never joins the word before it. The note
//! body's paragraphs follow the paragraph that carries the note. Entity and
//! character references (`&amp;`, `&#233;`) are decoded on every text path.

use std::sync::Arc;

use litchi_core::{OwnedSource, TextOutputOptions};
use litchi_odt::elements::element::Element;
use litchi_odt::elements::parser::{OrderElement, Parser};
use litchi_odt::elements::text::TextElements;
use litchi_odt::{Package, SourceBackedDocument};

mod support;

const MIMETYPE: &str = "application/vnd.oasis.opendocument.text";
const NAMESPACES: &str = concat!(
    r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0""#,
);

/// The body from the issue reports: a footnote after `Smith`, references in
/// the running text and in the note body, and a formatted span in the body.
const BODY: &str = concat!(
    "<text:p>Smith &amp; Jones",
    r#"<text:note text:id="ftn1" text:note-class="footnote">"#,
    "<text:note-citation>1</text:note-citation>",
    "<text:note-body><text:p>A <text:span>bold</text:span> note, 5 &lt; 6.</text:p></text:note-body>",
    "</text:note> said caf&#233;.</text:p>",
    "<text:p>Next</text:p>",
);

const EXPECTED: &str = "Smith & Jones said café.\nA bold note, 5 < 6.\nNext";

fn content() -> String {
    format!(
        r#"<office:document-content {NAMESPACES} office:version="1.3"><office:body><office:text>{BODY}</office:text></office:body></office:document-content>"#
    )
}

fn package() -> Vec<u8> {
    support::package(MIMETYPE, &[("content.xml", content().as_bytes())])
}

fn paragraph_texts(document: &litchi_odt::Document) -> Vec<String> {
    document
        .paragraphs()
        .unwrap()
        .iter()
        .map(|paragraph| paragraph.text().unwrap())
        .collect()
}

#[test]
fn issue_reproductions_read_as_expected() {
    let entities = format!(
        r#"<office:document-content {NAMESPACES}><office:body><office:text><text:p>Fish &amp; chips, 5 &lt; 6, caf&#233;</text:p></office:text></office:body></office:document-content>"#
    );
    assert_eq!(
        TextElements::extract_text(&entities).unwrap(),
        "Fish & chips, 5 < 6, café"
    );

    let note = format!(
        r#"<office:document-content {NAMESPACES}><office:body><office:text><text:p>Smith<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>A note.</text:p></text:note-body></text:note> said.</text:p></office:text></office:body></office:document-content>"#
    );
    assert_eq!(
        TextElements::extract_text(&note).unwrap(),
        "Smith said.\nA note."
    );
}

#[test]
fn packaged_document_text_paths_agree() {
    let bytes = package();
    let document = Package::from_bytes(&bytes).unwrap().document().unwrap();
    assert_eq!(document.text().unwrap(), EXPECTED);
    assert_eq!(
        paragraph_texts(&document),
        ["Smith & Jones said café.", "A bold note, 5 < 6.", "Next"]
    );

    let mut output = Vec::new();
    document
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap();
    assert_eq!(String::from_utf8(output).unwrap(), EXPECTED);

    let source = SourceBackedDocument::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    assert_eq!(source.text().unwrap(), EXPECTED);
    assert_eq!(source.paragraph_count().unwrap(), 3);
    assert_eq!(
        source.paragraph(1).unwrap().unwrap().text().unwrap(),
        "A bold note, 5 < 6."
    );
}

#[test]
fn flat_document_text_matches_the_packaged_document() {
    let flat = format!(
        r#"<?xml version="1.0"?><office:document {NAMESPACES} office:mimetype="{MIMETYPE}" office:version="1.3"><office:body><office:text>{BODY}</office:text></office:body></office:document>"#
    );
    let document = litchi_odt::flat::Document::from_bytes(flat.as_bytes()).unwrap();
    assert_eq!(document.text().unwrap(), EXPECTED);
}

#[test]
fn ordered_elements_keep_note_bodies_after_their_paragraph() {
    // A span inside a note body used to unbalance the element stack and fail
    // the whole parse.
    let elements = Parser::parse_elements_in_order(&content()).unwrap();
    let texts: Vec<String> = elements
        .iter()
        .map(|element| match element {
            OrderElement::Paragraph(paragraph) => paragraph.text().unwrap(),
            other => panic!("unexpected element {other:?}"),
        })
        .collect();
    assert_eq!(
        texts,
        ["Smith & Jones said café.", "A bold note, 5 < 6.", "Next"]
    );
}

#[test]
fn generic_element_tree_decodes_references() {
    let element =
        Element::from_bytes(b"<text:p>Fish &amp; chips caf&#233;<![CDATA[!]]></text:p>").unwrap();
    assert_eq!(element.get_text_recursive(), "Fish & chips café!");
    assert!(Element::from_bytes(b"<text:p>a&nbsp;b</text:p>").is_err());
}
