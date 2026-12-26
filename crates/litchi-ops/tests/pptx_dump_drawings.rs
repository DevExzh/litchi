//! Rebuilding drawings in a new PowerPoint presentation.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode};

const SLIDE: &str = "/slide[1]";
const GROUP: &str = "/slide[1]/group[1]";

fn add(file: File, kind: &'static str, props: &[(&str, &str)]) -> File {
    let mut node = NewNode::wire(kind);
    for &(k, v) in props {
        node = node.prop(Key::wire(k), v);
    }
    file.add(if kind == "slide" { "/" } else { SLIDE }, node)
        .unwrap()
        .file
}

fn deck(layout: &str) -> File {
    add(
        litchi_ops::create(FileFormat::Pptx).unwrap(),
        "slide",
        &[("layout", layout)],
    )
}

fn replay(file: &File) -> File {
    let output = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(file.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e}"));
    litchi_ops::open_bytes(output.file().to_bytes().unwrap()).unwrap()
}

fn shape(file: File, name: &str, x: &str) -> File {
    add(
        file,
        "shape",
        &[
            ("width", "1in"),
            ("height", "1in"),
            ("x", x),
            ("name", name),
            ("text", name),
        ],
    )
}

fn pair() -> File {
    shape(shape(deck("Blank"), "First", "1in"), "Second", "2in")
}

fn group(file: File) -> File {
    add(file, "group", &[("name", "Pair"), ("shapes", "1,2")])
}

fn edit_xml(file: &File, edit: impl FnOnce(&str) -> String) -> File {
    let mut opc =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = opc
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let new = edit(xml);
    assert_ne!(new, xml);
    part.set_blob(new.into_bytes());
    let mut bytes = Vec::new();
    opc.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn malformed_group_geometry_is_omitted() {
    let file = edit_xml(&group(pair()), |xml| {
        xml.replacen(r#"prst="rect""#, r#"prst="0.00000000001""#, 1)
    });
    assert!(replay(&file).get(GROUP).is_ok());
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("geometry"))
    );
}
