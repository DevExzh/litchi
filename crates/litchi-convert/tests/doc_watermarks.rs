//! Word stores independent watermark copies for default, first and even pages.
#![cfg(feature = "word")]

use litchi_convert::{Options, word::doc_to_docx};
use litchi_docx::document::WatermarkShape;

fn convert(input: &[u8]) -> litchi_docx::Package {
    let source = litchi_doc::Package::from_bytes(input).unwrap();
    doc_to_docx(&source, &Options::new()).unwrap().output
}

#[test]
fn distinct_text_marks_follow_header_kinds() {
    let package = convert(include_bytes!(
        "../../../test-data/word/watermarks/mixed.doc"
    ));
    for (name, text, font, rotation) in [
        ("/word/header1.xml", "PUBLIC", "Calibri", 90.),
        ("/word/header2.xml", "PUBLIC", "Calibri", 90.),
        ("/word/header3.xml", "PRIVATE", "Arial", 315.),
    ] {
        let xml = package.part_xml(name).unwrap().unwrap();
        let marks = WatermarkShape::all(&xml).unwrap();
        assert_eq!(marks.len(), 1, "{name}");
        let m = &marks[0];
        assert_eq!(m.text.as_deref(), Some(text), "{name}");
        assert_eq!(m.font.as_deref(), Some(font));
        assert_eq!(m.rotation, Some(rotation));
        assert_eq!(m.opacity.as_deref(), Some("0.5"));
        assert_eq!(m.size.as_deref(), Some("1pt"));
        assert_eq!(m.width.as_deref(), Some("439.9pt"));
        assert_eq!(m.height.as_deref(), Some("219.95pt"));
    }
}

#[test]
fn picture_marks_keep_their_media_without_an_extra_floating_picture() {
    let package = convert(include_bytes!(
        "../../../test-data/word/watermarks/picture.doc"
    ));
    let doc = package.document().unwrap();
    let pictures = doc.image_watermarks().unwrap();
    assert_eq!(pictures.len(), 3);
    for entry in package.header_footer_entries().unwrap() {
        if entry.role() == litchi_docx::header_footer::Role::Header {
            let xml = package.part_xml(entry.name()).unwrap().unwrap();
            let text = std::str::from_utf8(&xml).unwrap();
            assert!(!text.contains("<wp:anchor"));
            assert!(!text.contains("blacklevel"), "the source is not washed out");
            let mark = WatermarkShape::first(&xml).unwrap().unwrap();
            assert_eq!(mark.width.as_deref(), Some("300pt"));
            assert_eq!(mark.height.as_deref(), Some("150pt"));
        }
    }
}
