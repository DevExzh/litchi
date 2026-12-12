//! Source-preserving edits to existing PresentationML properties.
#![cfg(feature = "pptx")]

use std::path::Path;

use litchi_ops::{Code, File, Key, NewNode, open_bytes};

const TABLE: &str = "/slide[1]/table[1]";
const SHAPE: &str = "/slide[1]/shape[1]";
const SLIDE: &str = "/ppt/slides/slide1.xml";
const SHAPES: &str = "ooxml/pptx/shapes.pptx";

fn fixture(relative: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(relative),
    )
    .unwrap()
}

fn edit_part(bytes: &[u8], name: &str, edit: impl FnOnce(&str) -> String) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new(name).unwrap())
        .unwrap();
    let xml = edit(std::str::from_utf8(part.blob()).unwrap());
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    bytes
}

fn replace(xml: &str, old: &str, new: &str) -> String {
    assert!(xml.contains(old), "fixture has no {old}");
    xml.replacen(old, new, 1)
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn an_empty_row_cannot_receive_the_fourth_column() {
    for row in [r#"<a:tr h="609600"/>"#, r#"<a:tr h="609600"></a:tr>"#] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            let from = xml.find("<a:tr ").unwrap();
            let to = from + xml[from..].find("</a:tr>").unwrap() + "</a:tr>".len();
            let mut xml = xml.to_owned();
            xml.replace_range(from..to, row);
            xml
        });
        let file = open_bytes(bytes.clone()).unwrap();
        let added = file.add(
            TABLE,
            NewNode::wire("col")
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("text"), "Last"),
        );
        assert_eq!(
            added.expect_err("unrepresentable column").code(),
            Code::UnsupportedType
        );
        assert!(file.to_bytes().unwrap() == bytes);
    }
}
#[test]
fn padded_percentages_are_readable() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(
            xml,
            "<a:spAutoFit/>",
            r#"<a:normAutofit fontScale=" &#x38;0000 "/>"#,
        )
    });
    assert_eq!(
        value(&open_bytes(bytes).unwrap(), SHAPE, "fontScale").as_deref(),
        Some("80%")
    );
}
