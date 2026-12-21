//! DOCX list numbering in Markdown, through `litchi::open` and
//! `litchi::open_bytes` (these tests were ported from the facade's
//! `Document`).

#![cfg(all(feature = "docx", feature = "markdown"))]

use std::io::{Cursor, Write};

use litchi::markdown::ToMarkdown;
use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

const CONTENT_TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#;
const ROOT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
const DOCUMENT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
const STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;

fn docx(document_xml: &str, numbering_xml: &str) -> Vec<u8> {
    let cursor = Cursor::new(Vec::new());
    let mut archive = ZipWriter::new(cursor);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, contents) in [
        ("[Content_Types].xml", CONTENT_TYPES),
        ("_rels/.rels", ROOT_RELS),
        ("word/document.xml", document_xml),
        ("word/_rels/document.xml.rels", DOCUMENT_RELS),
        ("word/numbering.xml", numbering_xml),
        ("word/styles.xml", STYLES),
    ] {
        archive.start_file(name, options).unwrap();
        archive.write_all(contents.as_bytes()).unwrap();
    }
    archive.finish().unwrap().into_inner()
}

#[test]
fn renders_resolved_numbering_semantics() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10"/></w:numPr></w:pPr><w:r><w:t>bullet &amp; *</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="20"/></w:numPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="20"/></w:numPr></w:pPr><w:r><w:t>nested</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="20"/></w:numPr></w:pPr><w:r><w:t>nested two</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="21"/></w:numPr></w:pPr><w:r><w:t>restart</w:t></w:r></w:p></w:body></w:document>"#;
    let numbering_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl></w:abstractNum><w:num w:numId="10"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="20"><w:abstractNumId w:val="2"/></w:num><w:num w:numId="21"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride></w:num></w:numbering>"#;
    let bytes = docx(document_xml, numbering_xml);
    let document = litchi::open_bytes(bytes.clone()).unwrap();
    let temporary = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(temporary.path(), bytes).unwrap();
    let source_document = litchi::open(temporary.path()).unwrap();

    let expected =
        "- bullet \\& \\*\n\n1. one\n\n   1. nested\n\n   2. nested two\n\n3) restart\n\n";
    assert_eq!(document.to_markdown().unwrap(), expected);
    assert_eq!(source_document.to_markdown().unwrap(), expected);
}

#[test]
fn rejects_missing_numbering_definition() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="999"/></w:numPr></w:pPr><w:r><w:t>missing</w:t></w:r></w:p></w:body></w:document>"#;
    let numbering_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
    let bytes = docx(document_xml, numbering_xml);
    let document = litchi::open_bytes(bytes.clone()).unwrap();
    let temporary = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(temporary.path(), bytes).unwrap();
    let source_document = litchi::open(temporary.path()).unwrap();

    assert!(document.to_markdown().is_err());
    assert!(source_document.to_markdown().is_err());
}

fn render_list(body: &str, levels: &str) -> litchi::Result<String> {
    let namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let bytes = docx(
        &format!(r#"<w:document xmlns:w="{namespace}"><w:body>{body}</w:body></w:document>"#),
        &format!(
            r#"<w:numbering xmlns:w="{namespace}">
               <w:abstractNum w:abstractNumId="0">{levels}</w:abstractNum>
               <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
               </w:numbering>"#
        ),
    );
    litchi::open_bytes(bytes)?.to_markdown()
}

#[test]
fn unnumbered_levels_keep_paragraph_styles_and_literal_labels() {
    let body = r#"
        <w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr><w:r><w:t>a * b</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="WBCode"/></w:pPr><w:r><w:t>b * c</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>1. text</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr><w:r><w:t>read</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr><w:r><w:t>joined</w:t></w:r></w:p>"#;
    let levels = r#"
        <w:lvl w:ilvl="0"><w:numFmt w:val="none"/><w:pStyle w:val="Code"/><w:lvlText w:val=""/></w:lvl>
        <w:lvl w:ilvl="1"><w:numFmt w:val="none"/><w:pStyle w:val="Quote"/><w:lvlText w:val="*Note*:"/></w:lvl>
        <w:lvl w:ilvl="2"><w:numFmt w:val="none"/><w:pStyle w:val="Note"/><w:suff w:val="nothing"/><w:lvlText w:val="Note:"/></w:lvl>
        <w:lvl w:ilvl="3"><w:numFmt w:val="none"/><w:pStyle w:val="WBCode"/><w:isLgl/><w:lvlText w:val="Example%4:"/></w:lvl>"#;
    assert_eq!(
        render_list(body, levels).unwrap(),
        "~~~\na * b\n~~~\n\nExample:\n\n~~~\nb * c\n~~~\n\n1\\. text\n\n> \\*Note\\*: read\n\nNote:joined\n\n"
    );
}

#[test]
fn unsupported_reference_in_an_unnumbered_label_is_refused() {
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr><w:r><w:t>body</w:t></w:r></w:p>"#;
    let levels = r#"
        <w:lvl w:ilvl="0"><w:numFmt w:val="ordinal"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="1"><w:numFmt w:val="none"/><w:pStyle w:val="Note"/><w:lvlText w:val="Note %1:"/></w:lvl>"#;
    let error = render_list(body, levels).unwrap_err();
    assert!(error.to_string().contains("numbering level text"));
}

#[test]
fn missing_numbering_level_uses_its_own_decimal_counter() {
    let body = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>child</w:t></w:r></w:p>"#;
    let levels = r#"<w:multiLevelType w:val="singleLevel"/>
        <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>"#;
    assert_eq!(
        render_list(&body.repeat(2), levels).unwrap(),
        "1. child\n\n2. child\n\n"
    );
}

#[test]
fn deep_numbered_headings_use_six_hashes() {
    let mut levels = String::new();
    let mut body = String::new();
    for level in 1..=9 {
        let index = level - 1;
        levels.push_str(&format!(
            r#"<w:lvl w:ilvl="{index}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading{level}"/><w:lvlText w:val="%{level}."/></w:lvl>"#
        ));
        if level > 6 {
            body.push_str(&format!(
                r#"<w:p><w:pPr><w:pStyle w:val="Heading{level}"/></w:pPr><w:r><w:t>Title {level}</w:t></w:r></w:p>"#
            ));
        }
    }
    assert_eq!(
        render_list(&body, &levels).unwrap(),
        "###### 1. Title 7\n\n###### 1. Title 8\n\n###### 1. Title 9\n\n"
    );
}

#[test]
fn list_children_follow_rendered_marker_columns() {
    let levels = r#"
        <w:lvl w:ilvl="0"><w:start w:val="9"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="2"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>"#;
    let item = |level, text: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#
        )
    };
    let body = [
        item(0, "  nine"),
        item(2, "bullet</w:t><w:br/><w:br/><w:t>continuation"),
        item(3, "grandchild"),
        item(0, "ten"),
        item(2, ""),
        item(3, "&#9;child"),
        item(0, ""),
        item(2, "under empty"),
        item(0, "twelve"),
        String::from("<w:p><w:r><w:t>break</w:t></w:r></w:p>"),
        item(2, "orphan"),
    ]
    .concat();
    assert_eq!(
        render_list(&body, levels).unwrap(),
        "9. &#32; nine\n\n   - bullet\n\n     continuation\n\n     1. grandchild\n\n10. ten\n\n    1. &#9;child\n\n11.\n    - under empty\n\n12. twelve\n\nbreak\n\n- orphan\n\n"
    );
}

#[test]
fn dropped_bullet_keeps_ordered_restarts_separate() {
    let markdown = render_mixed_list(&[
        (1, 0, "one"),
        (1, 0, "two"),
        (2, 0, ""),
        (3, 0, "restart"),
        (3, 0, "next"),
    ]);
    assert_eq!(markdown, "1. one\n\n2. two\n\n1) restart\n\n2) next\n\n");
    let html = litchi_markdown::reader::Snapshot::read(&markdown)
        .unwrap()
        .to_html()
        .unwrap();
    assert_eq!(html.matches("<ol>").count(), 2, "{html}");
}

#[test]
fn dropped_bullet_keeps_children_under_the_previous_item() {
    let markdown = render_mixed_list(&[
        (2, 0, "A"),
        (2, 0, ""),
        (2, 1, "child of empty"),
        (2, 0, "B"),
    ]);
    assert_eq!(markdown, "- A\n\n  1. child of empty\n\n- B\n\n");
}

fn render_mixed_list(items: &[(u8, u8, &str)]) -> String {
    let namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let mut body = String::new();
    for (num, level, text) in items {
        body.push_str(&format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        ));
    }
    let numbering = format!(
        r#"<w:numbering xmlns:w="{namespace}">
        <w:abstractNum w:abstractNumId="1">
          <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
        </w:abstractNum>
        <w:abstractNum w:abstractNumId="2">
          <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
          <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>
        </w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
        <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
        <w:num w:numId="3"><w:abstractNumId w:val="1"/>
          <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
        </w:num></w:numbering>"#
    );
    let xml = format!(r#"<w:document xmlns:w="{namespace}"><w:body>{body}</w:body></w:document>"#);
    litchi::open_bytes(docx(&xml, &numbering))
        .unwrap()
        .to_markdown()
        .unwrap()
}

#[test]
fn consecutive_code_uses_one_fence_per_style_and_keeps_blank_lines() {
    let body = r#"
        <w:p><w:pPr><w:pStyle w:val="wBCode"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="WBCode"/></w:pPr></w:p>
        <w:p><w:pPr><w:pStyle w:val="WBCode"/></w:pPr><w:r><w:t>~~~~</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>
        <w:p><w:r><w:t>break</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr><w:r><w:t>three</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr><w:hyperlink w:anchor="target"><w:r><w:t>four</w:t></w:r></w:hyperlink></w:p>"#;
    let levels = r#"<w:lvl w:ilvl="0"><w:numFmt w:val="none"/><w:pStyle w:val="Code"/><w:lvlText w:val=""/></w:lvl>"#;
    assert_eq!(
        render_list(body, levels).unwrap(),
        "~~~~~\none\n\n~~~~\n~~~~~\n\n~~~\ntwo\n~~~\n\nbreak\n\n~~~\nthree\nfour\n~~~\n\n"
    );
}

#[test]
fn leading_whitespace_is_prose_even_across_emphasis_boundaries() {
    let body = r#"
        <w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">   </w:t></w:r><w:r><w:t xml:space="preserve">   x</w:t></w:r></w:p>
        <w:p><w:r><w:tab/><w:t>y</w:t></w:r></w:p>
        <w:p><w:r><w:t xml:space="preserve">    z</w:t></w:r></w:p>"#;
    assert_eq!(
        render_list(body, "").unwrap(),
        "&#32;     x\n\n&#9;y\n\n&#32;   z\n\n"
    );
}
