//! The end mark of a paragraph follows the format of its text: PowerPoint
//! calls the format mixed otherwise, and types text at the end in the mark's.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, Props};

fn slide_xml(file: &File) -> String {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    let mut member = archive.by_name("ppt/slides/slide1.xml").unwrap();
    member.read_to_string(&mut text).unwrap();
    text
}

fn deck(text: &'static str) -> File {
    let slide = NewNode::wire("slide").prop(Key::wire("layout"), "Blank");
    let shape = NewNode::wire("shape")
        .prop(Key::wire("text"), text)
        .prop(Key::wire("width"), "2in")
        .prop(Key::wire("height"), "1in");
    let file = litchi_ops::create(FileFormat::Pptx).unwrap();
    let file = file.add("/", slide).unwrap().file;
    file.add("/slide[1]", shape).unwrap().file
}

fn set(file: &File, path: &str, props: &[(&'static str, &'static str)]) -> File {
    file.set(path, Props::from_wire(props.iter().copied()))
        .unwrap()
}

#[test]
fn new_text_needs_no_mark_and_an_empty_shape_keeps_its_format_there() {
    let xml = slide_xml(&set(&deck("a"), "/slide[1]/shape[1]", &[("size", "40pt")]));
    assert!(!xml.contains("endParaRPr"), "{xml}");
    let xml = slide_xml(&set(&deck(""), "/slide[1]/shape[1]", &[("size", "40pt")]));
    assert!(xml.contains(r#"<a:endParaRPr sz="4000"/>"#), "{xml}");
}

/// PowerPoint wrote the text of this deck, with a mark of its own.
#[test]
fn an_existing_mark_takes_the_format_of_the_whole_paragraph_only() {
    const TEXT: &str = "/slide[1]/shape[1]";
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let mark = |file: &File| {
        let xml = slide_xml(file);
        let at = xml.find("<a:endParaRPr").expect("a mark");
        xml[at..at + xml[at..].find("</a:p>").unwrap()].to_owned()
    };
    let before = mark(&file);
    assert!(!before.contains("b=\""), "{before}");

    let bold = set(&file, TEXT, &[("bold", "true")]);
    assert!(mark(&bold).contains("b=\"1\""), "{}", mark(&bold));
    let same = set(&bold, TEXT, &[("bold", "true")]);
    assert!(same.to_bytes().unwrap() == bold.to_bytes().unwrap());
    let text = set(&file, TEXT, &[("text", "New"), ("italic", "true")]);
    assert!(mark(&text).contains("i=\"1\""), "{}", mark(&text));

    let run = format!("{TEXT}/paragraph[1]/run[1]");
    assert_eq!(mark(&set(&file, &run, &[("bold", "true")])), before);
}
