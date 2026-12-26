//! The title of DOCX tables of contents and the mode of equations.
#![cfg(feature = "docx")]

use std::io::{Read, Write};

use litchi_core::FileFormat;
use litchi_ops::batch::{BatchItem, SourceLimits};
use litchi_ops::{BatchMode, Code, File, Key, PropValue, Props};

fn batch(file: &File, json: &str) -> File {
    let items: Vec<BatchItem<'_>> =
        litchi_ops::batch::from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    file.batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|error| panic!("{json}: {error}"))
        .file()
        .clone()
}

fn blank() -> File {
    litchi_ops::create(FileFormat::Docx).unwrap()
}

fn get(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"));
    let view = node.view();
    let mut format = view.format().unwrap();
    format
        .find(|property| property.key() == key)
        .map(|property| property.to_string())
}

fn set<'a>(file: &File, path: &str, key: &'a str, value: impl Into<PropValue<'a>>) -> File {
    file.set(path, Props::new().with(Key::wire(key), value.into()))
        .unwrap_or_else(|error| panic!("{path} {key}: {error}"))
}

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    zip.by_name(name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

/// `file` with another main part body.
fn with_body(body: &str) -> File {
    let bytes = blank().to_bytes().unwrap();
    let mut source = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut target = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut entry = source.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).unwrap();
        if name == "word/document.xml" {
            data = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{body}<w:sectPr/></w:body></w:document>"#
            )
            .into_bytes();
        }
        target
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        target.write_all(&data).unwrap();
    }
    litchi_ops::open_bytes(target.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn a_title_is_read_changed_removed_and_added() {
    let file = batch(
        &blank(),
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Before"}},
        {"command":"add","parent":"/body","type":"toc","props":{"title":"Contents"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"After"}}
        ]"#,
    );
    assert_eq!(get(&file, "/toc[1]", "title").as_deref(), Some("Contents"));
    let same = set(&file, "/toc[1]", "title", "Contents");
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let changed = set(&file, "/toc[1]", "title", "Overview");
    assert_eq!(
        get(&changed, "/toc[1]", "title").as_deref(),
        Some("Overview")
    );
    let back = set(&changed, "/toc[1]", "title", "Contents");
    assert_eq!(
        part(&back, "word/document.xml"),
        part(&file, "word/document.xml")
    );
    let gone = set(&changed, "/toc[1]", "title", PropValue::Null);
    assert_eq!(get(&gone, "/toc[1]", "title"), None);
    let text = |at: usize| {
        let node = gone.get(&format!("/body/p[{at}]")).unwrap();
        node.view().text().unwrap().unwrap().into_owned()
    };
    assert_eq!((text(1).as_str(), text(3).as_str()), ("Before", "After"));
    let again = set(&gone, "/toc[1]", "title", PropValue::Null);
    assert_eq!(again.to_bytes().unwrap(), gone.to_bytes().unwrap());
    let added = set(&gone, "/toc[1]", "title", "Contents");
    assert_eq!(get(&added, "/toc[1]", "title").as_deref(), Some("Contents"));
    assert_eq!(
        part(&added, "word/document.xml"),
        part(&file, "word/document.xml")
    );
}

#[test]
fn a_title_and_the_switches_change_together() {
    let file = batch(
        &blank(),
        r#"[
        {"command":"add","parent":"/body","type":"toc","props":{}},
        {"command":"add","parent":"/body","type":"toc","props":{"title":"Second"}},
        {"command":"set","path":"/toc[1]","props":{"title":"First","levels":"1-2"}},
        {"command":"set","path":"/toc[2]","props":{"levels":"1-4","title":"Other"}}
        ]"#,
    );
    for (toc, title, levels) in [(1, "First", "1-2"), (2, "Other", "1-4")] {
        let path = format!("/toc[{toc}]");
        assert_eq!(get(&file, &path, "title").as_deref(), Some(title));
        assert_eq!(get(&file, &path, "levels").as_deref(), Some(levels));
    }
}

/// Word keeps its own table of contents in a content control.
#[test]
fn the_title_in_a_content_control_is_found() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC \o "1-3"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>x</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let file = with_body(&format!(
        r#"<w:p/><w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Contents</w:t></w:r></w:p>{field}</w:sdtContent></w:sdt>"#
    ));
    assert_eq!(get(&file, "/toc[1]", "title").as_deref(), Some("Contents"));
    let changed = set(&file, "/toc[1]", "title", "Index");
    let xml = part(&changed, "word/document.xml");
    assert!(
        xml.contains("<w:rPr><w:b/></w:rPr><w:t>Index</w:t>"),
        "{xml}"
    );
    let gone = set(&changed, "/toc[1]", "title", "");
    assert!(!part(&gone, "word/document.xml").contains("TOCHeading"));
    let added = set(&gone, "/toc[1]", "title", "Index");
    let xml = part(&added, "word/document.xml");
    assert!(
        xml.contains(r#"<w:sdtContent><w:p><w:pPr><w:pStyle w:val="TOCHeading"/>"#),
        "{xml}"
    );
    // A paragraph in another style is no title.
    let plain = with_body(&format!("<w:p><w:r><w:t>Text</w:t></w:r></w:p>{field}"));
    assert_eq!(get(&plain, "/toc[1]", "title"), None);
}

const MATH: &str = "<m:oMath><m:r><m:t>a</m:t></m:r></m:oMath>";

#[test]
fn an_equation_moves_into_the_line_and_out_of_it() {
    let text = "<w:r><w:t>text</w:t></w:r>";
    let file = with_body(&format!("<w:p>{text}{MATH}{MATH}</w:p>"));
    let shown = set(&file, "/body/p[1]/oMath[2]", "mode", "display");
    assert!(
        part(&shown, "word/document.xml")
            .contains(&format!("{MATH}<m:oMathPara>{MATH}</m:oMathPara></w:p>"))
    );
    let path = "/body/p[1]/oMathPara[1]";
    assert_eq!(get(&shown, path, "mode").as_deref(), Some("display"));
    let same = set(&shown, path, "mode", "display");
    assert_eq!(same.to_bytes().unwrap(), shown.to_bytes().unwrap());
    let back = set(&shown, path, "mode", "inline");
    assert_eq!(
        part(&back, "word/document.xml"),
        part(&file, "word/document.xml")
    );
}

#[test]
fn an_equation_alone_in_its_paragraph_changes_its_mode() {
    let file = with_body(&format!(
        r#"<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>{MATH}</m:oMathPara></w:p>"#
    ));
    let line = set(&file, "/body/oMathPara[1]", "mode", "inline");
    assert!(part(&line, "word/document.xml").contains(&format!("<w:p>{MATH}</w:p>")));
    assert_eq!(
        get(&line, "/body/p[1]/oMath[1]", "mode").as_deref(),
        Some("inline")
    );
}

/// The markup of the equation can declare its own namespace.
#[test]
fn a_mode_keeps_the_names_of_the_markup_bound() {
    let math = r#"<x:oMath xmlns:x="http://schemas.openxmlformats.org/officeDocument/2006/math"><x:r><x:t>a</x:t></x:r></x:oMath>"#;
    let file = with_body(&format!("<w:p>{math}</w:p>"));
    let shown = set(&file, "/body/p[1]/oMath[1]", "mode", "display");
    assert_eq!(
        get(&shown, "/body/oMathPara[1]", "mode").as_deref(),
        Some("display")
    );
    let outer = math.replace(
        r#" xmlns:x="http://schemas.openxmlformats.org/officeDocument/2006/math""#,
        "",
    );
    let file = with_body(&format!(
        r#"<w:p><x:oMathPara xmlns:x="http://schemas.openxmlformats.org/officeDocument/2006/math">{outer}</x:oMathPara></w:p>"#
    ));
    let line = set(&file, "/body/oMathPara[1]", "mode", "inline");
    assert!(part(&line, "word/document.xml").contains(&format!("<w:p>{math}</w:p>")));
}

#[cfg(feature = "equation")]
#[test]
fn a_formula_and_a_mode_change_together() {
    let file = with_body(&format!("<w:p><w:r><w:t>t</w:t></w:r>{MATH}</w:p>"));
    let props = Props::new()
        .with(Key::wire("mode"), "display")
        .with(Key::wire("formula"), "x^2");
    let file = file.set("/body/p[1]/oMath[1]", props).unwrap();
    let path = "/body/p[1]/oMathPara[1]";
    assert_eq!(get(&file, path, "latex").as_deref(), Some("x^{2}"));
}

#[test]
fn a_senseless_mode_is_refused() {
    let file = with_body(&format!("<w:p><w:r><w:t>t</w:t></w:r>{MATH}</w:p>"));
    let props = Props::new().with(Key::wire("mode"), "sideways");
    let error = file.set("/body/p[1]/oMath[1]", props).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}
