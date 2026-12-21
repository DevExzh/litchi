//! DOCX package semantics in Markdown, through `litchi::open`,
//! `litchi::open_bytes` and the eager owner (`SourceMode::Eager`).
//!
//! These tests were ported from the facade's `Document`. The two
//! projection tests compared the path route with the facade's byte route
//! only; they now also pin the Markdown the facade produced for their
//! documents, recorded before the facade types were removed.

#![cfg(all(feature = "docx", feature = "markdown"))]

use std::io::{Cursor, Write};

use litchi::markdown::{MarkdownOptions, ToMarkdown};
use litchi::{Code, File, FileFormat, OpenOptions, SourceMode};
use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

const CONTENT_TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>"#;
const ROOT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
const DOCUMENT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/a%20b" TargetMode="External"/><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/><Relationship Id="rIdOle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="rIdEndnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>"#;
const STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;
const FOOTNOTES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note &amp; *body*</w:t></w:r></w:p></w:footnote></w:footnotes>"#;
const ENDNOTES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>end note</w:t></w:r></w:p></w:endnote></w:endnotes>"#;
const PNG: &[u8] = b"\x89PNG\r\n\x1a\n";
const OLE_PAYLOAD: &[u8] = b"ole payload";

fn docx(document_xml: &str) -> Vec<u8> {
    docx_with_footnotes(document_xml, FOOTNOTES)
}

fn docx_with_footnotes(document_xml: &str, footnotes_xml: &str) -> Vec<u8> {
    let cursor = Cursor::new(Vec::new());
    let mut archive = ZipWriter::new(cursor);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, contents) in [
        ("[Content_Types].xml", CONTENT_TYPES.as_bytes()),
        ("_rels/.rels", ROOT_RELS.as_bytes()),
        ("word/document.xml", document_xml.as_bytes()),
        ("word/_rels/document.xml.rels", DOCUMENT_RELS.as_bytes()),
        ("word/styles.xml", STYLES.as_bytes()),
        ("word/footnotes.xml", footnotes_xml.as_bytes()),
        ("word/endnotes.xml", ENDNOTES.as_bytes()),
        ("word/media/p.png", PNG),
        ("word/embeddings/oleObject1.bin", OLE_PAYLOAD),
    ] {
        archive.start_file(name, options).unwrap();
        archive.write_all(contents).unwrap();
    }
    archive.finish().unwrap().into_inner()
}

/// The three routes of one in-memory DOCX: the positional source of a
/// temporary file, the owned bytes, and the eager owner.
fn routes(bytes: &[u8]) -> (tempfile::NamedTempFile, [(&'static str, File); 3]) {
    let temporary = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(temporary.path(), bytes).unwrap();
    let files = [
        ("path", litchi::open(temporary.path()).unwrap()),
        ("bytes", litchi::open_bytes(bytes.to_vec()).unwrap()),
        (
            "eager",
            litchi::open_bytes_with(
                bytes.to_vec(),
                &OpenOptions::new().source_mode(SourceMode::Eager),
            )
            .unwrap(),
        ),
    ];
    (temporary, files)
}

/// `error` reports that the source changed after open.
#[track_caller]
fn assert_source_changed(error: &litchi::Error) {
    use litchi::error::Source;
    use litchi::opc::OpcError;

    assert_eq!(error.code(), Code::IoError, "{error:?}");
    let changed = matches!(
        error.leaf(),
        Source::Core(litchi::common::Error::SourceChanged { .. })
            | Source::Opc(OpcError::SourceChanged { .. })
            | Source::Docx(litchi::docx::Error::Opc(OpcError::SourceChanged { .. }))
    );
    assert!(changed, "expected a source change, got {error:?}");
}

/// `result` is the typed refusal of a DOCX construct Markdown cannot place,
/// naming it.
#[track_caller]
fn assert_refused(result: litchi::Result<String>, needle: &str, route: &str) {
    let error = result.expect_err("Markdown refuses the construct");
    assert_eq!(error.code(), Code::UnsupportedElement, "{route}: {error:?}");
    assert!(error.message().contains(needle), "{route}: {error:?}");
    assert_eq!(error.format(), Some(FileFormat::Docx), "{route}: {error:?}");
}

/// Every route of `document_xml` renders `expected`.
#[track_caller]
fn assert_markdown(document_xml: &str, expected: &str) {
    let (_temporary, routes) = routes(&docx(document_xml));
    for (route, file) in &routes {
        assert_eq!(file.to_markdown().unwrap(), expected, "{route}");
    }
}

fn table_text(table: &litchi::view::document::Table) -> String {
    let mut text = String::new();
    for row in table.rows().unwrap() {
        for cell in row.cells().unwrap() {
            text.push_str(&cell.text().unwrap());
            text.push('|');
        }
    }
    text
}

#[test]
fn package_semantics_have_compact_golden_markdown() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r><w:hyperlink r:id="rIdLink" w:tooltip="tip &quot;q&quot;"><w:r><w:rPr><w:b/></w:rPr><w:t>site [x]</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="Picture &quot;one&quot;" descr="alt [image]"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:p><w:r><w:t>With note</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> and end</w:t></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p></w:body></w:document>"#;
    let bytes = docx(document_xml);
    let document = litchi::open_bytes(bytes.clone()).unwrap();
    let temporary = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(temporary.path(), bytes).unwrap();
    let source_document = litchi::open(temporary.path()).unwrap();

    let expected = "Before [**site \\[x\\]**](<https://example.test/a%20b> \"tip \\\"q\\\"\") after\n\n![alt \\[image\\]](<data:image/png;base64,iVBORw0KGgo=> \"Picture \\\"one\\\"\")\n\nWith note[^fn-1] and end[^en-2]\n\n[^fn-1]: note \\& \\*body\\*\n[^en-2]: end note\n";
    assert_eq!(document.to_markdown().unwrap(), expected);
    assert_eq!(source_document.to_markdown().unwrap(), expected);

    let mut file = std::fs::OpenOptions::new()
        .append(true)
        .open(temporary.path())
        .unwrap();
    file.write_all(b"source mutation").unwrap();
    assert_source_changed(&source_document.to_markdown().unwrap_err());
}

#[test]
fn parallel_option_preserves_serial_docx_markdown_output() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:body></w:document>"#;
    let document = litchi::open_bytes(docx(document_xml)).unwrap();

    let serial = document
        .to_markdown_with_options(&MarkdownOptions::new().with_parallel(false))
        .unwrap();
    let requested_parallel = document
        .to_markdown_with_options(&MarkdownOptions::new().with_parallel(true))
        .unwrap();

    assert_eq!(requested_parallel, serial);
    assert_eq!(serial, "First\n\nSecond\n\n");
}

/// The Markdown the facade's `Document` produced for the table document.
const TABLE_MARKDOWN: &str =
    "Before\n\n| A | B |\n|----------|----------|\n| C | D |\n\n\nAfter\n\n";

#[test]
fn source_path_table_projection_matches_eager_markdown() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#;
    let (_temporary, routes) = routes(&docx(document_xml));
    for (route, file) in &routes {
        let tables = file
            .document()
            .unwrap()
            .tables()
            .unwrap()
            .into_iter()
            .map(|table| table_text(&table))
            .collect::<Vec<_>>();
        assert_eq!(tables, ["A|B|C|D|"], "{route}");
        assert_eq!(file.to_markdown().unwrap(), TABLE_MARKDOWN, "{route}");
    }
}

#[test]
fn source_path_mce_projection_matches_eager_markdown() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:unsupported"><w:body><mc:AlternateContent><mc:Choice Requires="x"><w:p><w:r><w:t>choice</w:t></w:r></w:p></mc:Choice><mc:Fallback><w:p><w:r><w:t>fallback</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>"#;
    let (_temporary, routes) = routes(&docx(document_xml));
    for (route, file) in &routes {
        assert_eq!(file.text().unwrap(), "fallback", "{route}");
        // The Markdown the facade's `Document` produced.
        assert_eq!(file.to_markdown().unwrap(), "fallback\n\n", "{route}");
    }
}

#[test]
fn target_frame_leaves_the_markdown_destination_unchanged() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:hyperlink r:id="rIdLink" w:tgtFrame="_blank"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p></w:body></w:document>"#;
    assert_markdown(document_xml, "[site](<https://example.test/a%20b>)\n\n");
}

#[test]
fn innermost_link_owns_its_runs_and_proofing_marks_are_invisible() {
    let inner = r#"<w:hyperlink r:id="rIdLink" w:anchor="part" w:tooltip="tip"><w:r><w:t>on</w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:t>e</w:t></w:r><w:proofErr w:type="spellEnd"></w:proofErr></w:hyperlink>"#;
    assert_markdown(
        &body_document(&format!(
            r#"<w:p><w:hyperlink w:anchor="outer">{inner}</w:hyperlink></w:p><w:p><w:hyperlink w:anchor="outer"><w:r><w:t>a</w:t></w:r>{inner}<w:r><w:t>b</w:t></w:r></w:hyperlink></w:p>"#
        )),
        "[one](<https://example.test/a%20b#part> \"tip\")\n\n[a](<#outer>)[one](<https://example.test/a%20b#part> \"tip\")[b](<#outer>)\n\n",
    );
}

#[test]
fn unknown_hyperlink_children_are_still_refused() {
    for child in [
        r#"<x:proofErr xmlns:x="urn:foreign"/>"#,
        "<w:proofErr>unexpected</w:proofErr>",
    ] {
        let document_xml = body_document(&format!(
            r#"<w:p><w:hyperlink w:anchor="part"><w:r><w:t>link</w:t></w:r>{child}</w:hyperlink></w:p>"#,
        ));
        let (_temporary, routes) = routes(&docx(&document_xml));
        for (route, file) in &routes {
            assert_refused(file.to_markdown(), "hyperlink children", route);
        }
    }
}

#[test]
fn mixed_text_and_drawing_run_is_refused() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:t>before</w:t><w:drawing><wp:inline><wp:docPr id="1" name="p" descr="a"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
    let (_temporary, routes) = routes(&docx(document_xml));
    for (route, file) in &routes {
        assert_refused(
            file.to_markdown(),
            "interleaved DOCX text and embedded semantics",
            route,
        );
    }
}

#[test]
fn embedded_ole_object_projects_its_preview_image() {
    let document_xml = r##"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t xml:space="preserve">Solve </w:t></w:r><w:r><w:object><v:shape id="_x0000_i1025" type="#_x0000_t75" alt="equation" style="width:16.7pt;height:14pt" o:ole=""><v:imagedata r:id="rIdImage" o:title="equation"/></v:shape><o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1468075725" r:id="rIdOle"/></w:object></w:r><w:r><w:t xml:space="preserve"> now</w:t></w:r></w:p></w:body></w:document>"##;
    assert_markdown(
        document_xml,
        "Solve ![equation](<data:image/png;base64,iVBORw0KGgo=> \"equation\") now\n\n",
    );
}

#[test]
fn embedded_ole_object_with_unresolvable_preview_degrades_to_alt_text() {
    let document_xml = r##"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t xml:space="preserve">Value: </w:t></w:r><w:r><w:object><v:shape id="_x0000_i1025" type="#_x0000_t75" alt="equation preview" style="width:16.7pt;height:14pt" o:ole=""><v:imagedata r:id="rIdMissing" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1468075725" r:id="rIdOle"/></w:object></w:r></w:p></w:body></w:document>"##;
    assert_markdown(document_xml, "Value: ![equation preview]\n\n");
}

#[test]
fn floating_drawing_projects_as_image() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:positionH relativeFrom="page"><wp:posOffset>11430000</wp:posOffset></wp:positionH><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="floater"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body></w:document>"#;
    assert_markdown(
        document_xml,
        "![](<data:image/png;base64,iVBORw0KGgo=> \"floater\")\n\n",
    );
}

#[test]
fn bookmark_boundaries_are_invisible_to_markdown() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:r><w:t>kept</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p></w:body></w:document>"#;
    assert_markdown(document_xml, "kept\n\n");
}

/// A one-paragraph-body document whose body is `body`, with the namespaces
/// the inline wrappers use.
fn body_document(body: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>{body}</w:body></w:document>"#
    )
}

#[test]
fn proofing_permission_and_comment_markers_are_invisible_to_markdown() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:permStart w:id="1" w:edGrp="everyone"/><w:commentRangeStart w:id="0"/><w:proofErr w:type="spellStart"/><w:r><w:t>Speling</w:t></w:r><w:proofErr w:type="spellEnd"/><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"> kept</w:t></w:r><w:permEnd w:id="1"/></w:p>"#,
        ),
        "Speling kept\n\n",
    );
}

#[test]
fn smart_tags_custom_xml_and_insertions_show_their_runs() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:smartTagPr><w:attr w:name="n" w:val="v"/></w:smartTagPr><w:r><w:t>Paris</w:t></w:r></w:smartTag><w:customXml w:element="city"><w:r><w:t xml:space="preserve"> and </w:t></w:r></w:customXml><w:ins w:id="1" w:author="a"><w:r><w:t>Rome</w:t></w:r></w:ins><w:del w:id="2" w:author="a"><w:r><w:delText>Oslo</w:delText></w:r></w:del></w:p>"#,
        ),
        "Paris and Rome\n\n",
    );
}

#[test]
fn simple_and_complex_fields_show_their_cached_results() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> of </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        ),
        "Page 3 of 9\n\n",
    );
}

#[test]
fn page_and_column_breaks_separate_paragraphs() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:r><w:t>one</w:t><w:br w:type="page"/><w:t>two</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>three</w:t><w:br/><w:t>four</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:lastRenderedPageBreak/><w:t>five</w:t></w:r></w:p>"#,
        ),
        // A paragraph that holds only a page break is empty, as an empty
        // paragraph is.
        "one\n\ntwo\n\nthree\nfour\n\n\n\nfive\n\n",
    );
}

#[test]
fn symbols_and_positional_tabs_show_their_characters() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:r><w:t>a</w:t><w:sym w:font="Symbol" w:char="03B1"/><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>b</w:t></w:r></w:p>"#,
        ),
        "a\u{3b1}\tb\n\n",
    );
}

#[test]
fn legacy_vml_pictures_project_as_images_and_bare_shapes_show_nothing() {
    assert_markdown(
        &body_document(
            r#"<w:p><w:r><w:t xml:space="preserve">Logo </w:t></w:r><w:r><w:pict><v:shape alt="logo" style="width:10pt;height:10pt"><v:imagedata r:id="rIdImage" o:title="Logo"/></v:shape></w:pict></w:r><w:r><w:pict><v:line from="0,0" to="10,0"/></w:pict></w:r></w:p>"#,
        ),
        "Logo ![logo](<data:image/png;base64,iVBORw0KGgo=> \"Logo\")\n\n",
    );
}

#[test]
fn legacy_vml_text_boxes_are_refused() {
    let document_xml = body_document(
        r#"<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>boxed</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"#,
    );
    let (_temporary, routes) = routes(&docx(&document_xml));
    for (route, file) in &routes {
        assert_refused(file.to_markdown(), "VML text box", route);
    }
}

/// The runs of a complex field: its begin mark, its `instruction`, a
/// separator and `result` when there is one, and its end mark.
fn complex_field(instruction: &str, result: Option<&str>) -> String {
    let mut runs = format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>"#
    );
    if let Some(result) = result {
        runs.push_str(r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#);
        runs.push_str(result);
    }
    runs.push_str(r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#);
    runs
}

#[test]
fn hyperlink_fields_become_links() {
    let complex = complex_field(
        r#" HYPERLINK "https://example.test/x" \o "tip" "#,
        Some(r#"<w:r><w:t>site</w:t></w:r>"#),
    );
    assert_markdown(
        &body_document(&format!(
            r#"<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>{complex}<w:r><w:t xml:space="preserve"> or </w:t></w:r><w:fldSimple w:instr=" HYPERLINK \l &quot;part&quot; "><w:r><w:t>below</w:t></w:r></w:fldSimple></w:p>"#
        )),
        "See [site](<https://example.test/x> \"tip\") or [below](<#part>)\n\n",
    );
}

#[test]
fn hyperlink_field_crossing_a_paragraph_mark_links_each_result() {
    let document_xml = body_document(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "https://example.test/x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );
    assert_markdown(
        &document_xml,
        "[one](<https://example.test/x>)\n\n[two](<https://example.test/x>)\n\n",
    );
}

#[test]
fn split_link_instruction_with_end_at_start_of_next_paragraph() {
    let field = complex_field(
        r#" HYPERLINK "https://example.test/a b" \l "ch</w:instrText></w:r><w:r><w:instrText>apter" \o "say \"hi\"" \t "_blank" \h "#,
        Some("<w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p><w:p>"),
    );
    let next = complex_field(
        r#" HYPERLINK \l "last" "#,
        Some("<w:r><w:t>three</w:t></w:r>"),
    );
    assert_markdown(
        &body_document(&format!("<w:p>{field}{next}</w:p>")),
        "[one](<https://example.test/a%20b#chapter> \"say \\\"hi\\\"\")\n\n[two](<https://example.test/a%20b#chapter> \"say \\\"hi\\\"\")\n\n[three](<#last>)\n\n",
    );
}

#[test]
fn a_hyperlink_cannot_leak_into_another_story() {
    let document_xml = body_document(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>HYPERLINK\l "part"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>open</w:t></w:r></w:p>"#,
    );
    let file = litchi::open_bytes(docx(&document_xml)).unwrap();
    assert_refused(file.to_markdown(), "without an end", "bytes");
}

#[test]
fn bare_hyperlink_shows_cached_error_but_a_malformed_target_is_refused() {
    for instruction in [" HYPERLINK ", r" HYPERLINK \* MERGEFORMAT "] {
        let field = complex_field(
            instruction,
            Some("<w:r><w:t>Error! Hyperlink reference not valid.</w:t></w:r>"),
        );
        assert_markdown(
            &body_document(&format!("<w:p>{field}</w:p>")),
            "Error\\! Hyperlink reference not valid.\n\n",
        );
    }
    let field = complex_field(
        r#"HYPERLINK \l "broken"#,
        Some("<w:r><w:t>link</w:t></w:r>"),
    );
    let file = litchi::open_bytes(docx(&body_document(&format!("<w:p>{field}</w:p>")))).unwrap();
    assert_refused(file.to_markdown(), "target", "bytes");
}

#[test]
fn button_fields_without_a_result_show_their_button_text() {
    let macro_button = complex_field(" MACROBUTTON NoMacro Type name here ", None);
    let go_to_button = complex_field(" GOTOBUTTON top Back to top ", None);
    let hidden = complex_field(r#" TC "Entry" \l 1 "#, None);
    assert_markdown(
        &body_document(&format!(
            r#"<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r>{macro_button}<w:r><w:t xml:space="preserve">; </w:t></w:r>{go_to_button}{hidden}</w:p>"#
        )),
        "Name: Type name here; Back to top\n\n",
    );
}

#[test]
fn symbol_fields_without_a_result_show_their_character() {
    let bullet = complex_field(r#" SYMBOL 183 \f "Symbol" \s 10 \h "#, None);
    let copyright = complex_field(" SYMBOL 169 ", None);
    // Word stores an empty result for a symbol it draws.
    let dash = complex_field(" SYMBOL 151 ", Some(""));
    assert_markdown(
        &body_document(&format!(
            r#"<w:p>{bullet}<w:r><w:t xml:space="preserve"> item </w:t></w:r>{copyright}{dash}</w:p>"#
        )),
        "\u{f0b7} item \u{a9}\u{2014}\n\n",
    );
}

#[test]
fn fields_drawn_from_their_instruction_are_refused() {
    for (instruction, needle) in [
        (r#" EQ \f(1,2) "#, "DOCX EQ field"),
        (" SYMBOL 999999999 ", "DOCX SYMBOL field"),
    ] {
        let document_xml =
            body_document(&format!("<w:p>{}</w:p>", complex_field(instruction, None)));
        let (_temporary, routes) = routes(&docx(&document_xml));
        for (route, file) in &routes {
            assert_refused(file.to_markdown(), needle, route);
        }
    }
}

#[test]
fn note_mark_spacing_is_removed_only_at_the_start_of_the_body() {
    let document_xml = body_document(
        r#"<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#,
    );
    for separator in ["<w:tab/>", r#"<w:t xml:space="preserve">    </w:t>"#] {
        let footnotes = format!(
            r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:footnote w:id="1">
                <w:p><w:r><w:footnoteRef/></w:r><w:r>{separator}<w:t>first</w:t></w:r></w:p>
                <w:p><w:r><w:tab/><w:t>second</w:t></w:r></w:p>
              </w:footnote>
            </w:footnotes>"#
        );
        let file = litchi::open_bytes(docx_with_footnotes(&document_xml, &footnotes)).unwrap();
        assert_eq!(
            file.to_markdown().unwrap(),
            "Body[^fn-1]\n\n[^fn-1]: first\n    \n    &#9;second\n"
        );
    }
}

#[test]
fn notes_show_wrappers_and_fields_like_the_body() {
    let footnotes = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:proofErr w:type="spellStart"/><w:smartTag w:element="place"><w:r><w:t xml:space="preserve">tagged </w:t></w:r></w:smartTag>{}</w:p></w:footnote></w:footnotes>"#,
        complex_field(
            r#" HYPERLINK "https://example.test/n" "#,
            Some(r#"<w:r><w:t>link</w:t></w:r>"#)
        )
    );
    let document_xml = body_document(
        r#"<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#,
    );
    let (_temporary, routes) = routes(&docx_with_footnotes(&document_xml, &footnotes));
    for (route, file) in &routes {
        assert_eq!(
            file.to_markdown().unwrap(),
            "Body[^fn-1]\n\n[^fn-1]: tagged [link](<https://example.test/n>)\n",
            "{route}"
        );
    }
}

#[test]
fn fields_nested_in_an_instruction_are_not_shown() {
    // `{ IF { MERGEFIELD Gender } = "M" "Sir" "Madam" }`: the merge field's
    // result is part of the IF field's instruction.
    let document_xml = body_document(
        r#"<w:p><w:r><w:t xml:space="preserve">Dear </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MERGEFIELD Gender </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>«Gender»</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:instrText xml:space="preserve"> = "M" "Sir" "Madam" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Madam</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>,</w:t></w:r></w:p>"#,
    );
    assert_markdown(&document_xml, "Dear Madam,\n\n");
}

#[test]
fn hyperlink_field_sharing_one_run_with_its_result_is_refused() {
    let document_xml = body_document(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> HYPERLINK "https://example.test/x" </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>site</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );
    let (_temporary, routes) = routes(&docx(&document_xml));
    for (route, file) in &routes {
        assert_refused(
            file.to_markdown(),
            "shares a run with its field marks",
            route,
        );
    }
}
