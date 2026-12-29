use super::bytes_with_xml;
use litchi_ops::{File, Key, NewNode, Placement, Props};
use std::io::{Cursor, Read as _};

fn open(body: &str) -> File {
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap()
}

fn xml(file: &File) -> String {
    let mut x = String::new();
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut x)
        .unwrap();
    x
}

fn tracked() -> NewNode<'static> {
    NewNode::wire("paragraph")
        .prop(Key::wire("text"), "NEW")
        .prop(Key::wire("revision.author"), "Ada")
}

fn reject(f: &File, selector: &str) -> File {
    f.set(selector, Props::from_wire([("action", "reject")]))
        .unwrap()
}

fn check_end(f: &File, expected: usize) {
    let x = xml(f);
    let last = x.rsplit_once("<w:p>").unwrap().1;
    assert!(
        !last.contains("<w:rPr><w:ins") && !last.contains("<w:rPr xmlns:w="),
        "{last}"
    );
    for selector in ["/revision[@author=Ada]", "/revision"] {
        let result = reject(f, selector);
        assert_eq!(result.query("p").unwrap().count(), expected);
        assert!(!xml(&result).contains("Heading1"));
        assert!(!result.text().unwrap().contains("NEW"));
    }
}

#[test]
fn range_ends_do_not_take_a_paragraph_break() {
    for marker in [
        r#"<w:bookmarkEnd w:id="5"/>"#,
        r#"<w:permEnd w:id="2"/>"#,
        r#"<w:commentRangeEnd w:id="3"/>"#,
    ] {
        let source = open(&format!(r#"<w:p><w:r><w:t>old</w:t></w:r></w:p>{marker}"#));
        let node = tracked()
            .prop(Key::wire("style"), "Heading1")
            .at(Placement::after("/body/p[1]").unwrap());
        let file = source.add("/body", node).unwrap().file;
        check_end(&file, 1);
        assert!(xml(&reject(&file, "/revision")).contains(marker));
    }
}

#[test]
fn initial_paragraph_restores_the_blank_story() {
    let source = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let file = source
        .add("/body", tracked().prop(Key::wire("style"), "Heading1"))
        .unwrap()
        .file;
    check_end(&file, 1);
    assert_eq!(file.query("revision[@type=ins]").unwrap().count(), 1);
}

#[test]
fn preexisting_terminal_insertion_does_not_capture_the_new_break() {
    let source = open(
        r#"<w:p/><w:p><w:pPr><w:rPr><w:ins w:id="12" w:author="Ben"/></w:rPr></w:pPr><w:ins w:id="13" w:author="Ben"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#,
    );
    let file = source
        .add("/body", tracked().prop(Key::wire("style"), "Heading1"))
        .unwrap()
        .file;
    check_end(&file, 2);
    assert_eq!(
        reject(&file, "/revision[@author=Ada]").text().unwrap(),
        source.text().unwrap()
    );
    assert_eq!(
        reject(&file, "/revision").text().unwrap(),
        reject(&source, "/revision").text().unwrap()
    );
}

#[test]
fn unsupported_story_names_the_tracking_key_and_supported_location() {
    let file = open(
        "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
    );
    for target in ["/body/tbl[1]/tr[1]/tc[1]", "/body/sdt[1]"] {
        let err = file
            .add(target, tracked())
            .expect_err("nested tracked paragraph");
        assert_eq!(err.property_wire(), Some("revision.author"));
        assert!(err.message().contains("body"), "{err}");
    }
}
