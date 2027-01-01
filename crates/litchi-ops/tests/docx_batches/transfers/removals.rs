//! A removed paragraph takes its contents and leaves surviving range anchors at the cut.
use super::super::{XML, bytes_with_xml, main_document_xml};
use super::{check, items, open, parts};
use litchi_ops::{File, OpenOptions, SourceMode};
use std::io::{Cursor, Write as _};

fn with_xml(file: &File, xml: String, mode: SourceMode) -> File {
    let mut data = parts(file);
    data.insert("word/document.xml".into(), xml.into_bytes());
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in data {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&bytes).unwrap();
    }
    let bytes = zip.finish().unwrap().into_inner();
    litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(mode)).unwrap()
}

const FIRST: &str = r#"[{"command":"remove","path":"/body/p[1]"}]"#;
const SECOND: &str = r#"[{"command":"remove","path":"/body/p[2]"}]"#;

#[test]
fn both_ends_shorten_and_the_last_paragraph_takes_the_range() {
    let start =
        r#"<a:bookmarkStart a:id="7" a:name="Here"/><w:permStart w:id="7" w:edGrp="everyone"/>"#;
    let end = r#"<w:bookmarkEnd w:id="7"/><w:permEnd w:id="7"/>"#;
    let xml = XML.replace("<w:body><w:p>", &format!(r#"<w:body><w:p xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{start}"#))
        .replace("<w:p><w:r><w:t>second", "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>second")
        .replace("<w:sectPr/>", &format!("<w:p><w:r><w:t>third</w:t></w:r>{end}</w:p><w:p/><w:sectPr/>"));
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let left = check(&file, FIRST);
    let xml = main_document_xml(&left);
    assert!(
        xml.contains("<!--between--><w:p><w:pPr><w:keepNext/></w:pPr><a:bookmarkStart"),
        "{xml}"
    );
    assert!(xml.contains(r#"a:name="Here""#));
    assert!(xml.find("permStart").unwrap() < xml.find("second").unwrap());
    let right = check(&left, SECOND);
    let xml = main_document_xml(&right);
    assert!(xml.contains("</w:p><w:bookmarkEnd"), "{xml}");
    assert!(xml.contains("permEnd"));
    let last = check(&right, FIRST);
    let xml = main_document_xml(&last);
    assert!(!xml.contains("bookmark") && !xml.contains("perm"), "{xml}");
    let chain = check(
        &file,
        r#"[
        {"command":"remove","path":"/body/p[1]"},
        {"command":"remove","path":"/body/p[2]"},
        {"command":"remove","path":"/body/p[1]"}
    ]"#,
    );
    assert_eq!(main_document_xml(&chain), xml);
}

#[test]
fn a_comment_survives_until_its_reference_is_deleted() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = open(false).apply(&items(r#"[{"command":"add","parent":"/body/p[2]","type":"comment","props":{"text":"Note","author":"Ada"}}]"#)[0]).unwrap().into_file();
        let mut xml = main_document_xml(&file);
        let at = xml.find("<w:commentRangeStart").unwrap();
        let mark = xml
            .drain(at..at + xml[at..].find("/>").unwrap() + 2)
            .collect::<String>();
        xml.insert_str(xml.find("<w:r>").unwrap(), &mark);
        let file = with_xml(&file, xml, mode);
        let short = check(&file, FIRST);
        let xml = main_document_xml(&short);
        assert!(xml.find("commentRangeStart").unwrap() < xml.find("second").unwrap());
        assert_eq!(super::content(&short, "/comments/comment[1]"), "Note");
        for deleted in [check(&short, FIRST), check(&file, SECOND)] {
            assert!(!main_document_xml(&deleted).contains("comment"));
            assert!(deleted.get("/comments/comment[1]").is_err());
        }
    }
}
