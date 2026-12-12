//! Source-preserving edits to existing PresentationML properties.
#![cfg(feature = "pptx")]

use std::path::Path;

use litchi_ops::{Code, File, Key, NewNode, open_bytes, props};

const TABLE: &str = "/slide[1]/table[1]";
const SHAPE: &str = "/slide[1]/shape[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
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
        .map(|p| p.to_string())
}

fn assert_reapply(bytes: &[u8], path: &str, key: &str) {
    let file = open_bytes(bytes.to_vec()).unwrap();
    let before = value(&file, path, key).unwrap_or_else(|| panic!("missing {path}.{key}"));
    let after = file
        .set(path, props! { Key::wire(key) => before.as_str() })
        .unwrap();
    assert!(
        after.to_bytes().unwrap() == bytes,
        "{path}.{key}={before} republished the package"
    );
    assert_eq!(value(&after, path, key), Some(before));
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
#[test]
fn a_frame_extent_without_an_offset_can_be_resized() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(xml, r#"<a:off x="3810000" y="4724400"/>"#, "")
    });
    let file = open_bytes(bytes).unwrap();
    for (key, requested, expected) in [
        ("colWidths", "1in,1in,1in", "2.54cm,2.54cm,2.54cm"),
        ("rowHeight", "21pt", "21pt"),
    ] {
        let after = file
            .set(TABLE, props! { Key::wire(key) => requested })
            .unwrap()
            .to_bytes()
            .unwrap();
        assert_eq!(
            value(&open_bytes(after.clone()).unwrap(), TABLE, key).as_deref(),
            Some(expected)
        );
        assert_reapply(&after, TABLE, key);
    }
}
#[test]
fn modified_cell_colors_do_not_report_a_flat_fill() {
    for color in [
        r#"<a:srgbClr val="FF0000"><a:shade val="0%"/></a:srgbClr>"#,
        r#"<a:schemeClr val="accent1"><a:alpha val="0"/></a:schemeClr>"#,
    ] {
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            replace(
                xml,
                "<a:tcPr/>",
                &format!("<a:tcPr><a:solidFill>{color}</a:solidFill></a:tcPr>"),
            )
        });
        assert_eq!(value(&open_bytes(bytes).unwrap(), CELL, "fill"), None);
    }
}
#[test]
fn reapplying_system_theme_colors_keeps_their_bindings() {
    let bytes = fixture(SHAPES);
    for key in ["theme.color.dk1", "theme.color.lt1"] {
        assert_reapply(&bytes, "/", key);
    }
}
#[test]
fn equivalent_line_width_leaves_the_package_intact() {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(
            xml,
            "<a:noFill/></p:spPr>",
            r#"<a:noFill/><a:ln w="0038100"/></p:spPr>"#,
        )
    });
    assert_reapply(&bytes, SHAPE, "lineWidth");
}
