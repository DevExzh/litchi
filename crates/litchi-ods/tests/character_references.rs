//! Entity and character references in cell text.
//!
//! quick-xml reports `&amp;`, `&lt;` or `&#233;` as events of their own; every
//! text projection must decode them instead of dropping the characters.

use std::sync::Arc;

use litchi_core::{OwnedSource, TextOutputOptions};
use litchi_ods::{Builder, Package, SourceBackedSpreadsheet};

fn package() -> Vec<u8> {
    let content = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?>"#,
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3">"#,
        r#"<office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-row>"#,
        r#"<table:table-cell office:value-type="string"><text:p>5 &lt; 6</text:p></table:table-cell>"#,
        r#"<table:table-cell office:value-type="string"><text:p>Smith &amp; Jones caf&#233; &#x41;&gt;</text:p></table:table-cell>"#,
        r#"</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#,
    );
    Builder::new()
        .content_xml(content.to_string())
        .build()
        .unwrap()
        .to_bytes()
        .unwrap()
}

#[test]
fn cell_text_keeps_entity_and_character_references() {
    let bytes = package();
    let workbook = Package::from_bytes(&bytes).unwrap().workbook().unwrap();
    let text = workbook.text().unwrap();
    assert_eq!(text, "5 < 6\tSmith & Jones café A>");

    let mut output = Vec::new();
    workbook
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap();
    assert_eq!(String::from_utf8(output).unwrap(), text);

    let source = SourceBackedSpreadsheet::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    assert_eq!(source.text().unwrap(), text);
}
