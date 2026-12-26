//! Replay the table grid and account for omissions in PowerPoint dumps.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode};

const SLIDE: &str = "/slide[1]";
const TABLE: &str = "/slide[1]/table[1]";

fn deck() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file
}

fn rewrite(file: &File, change: impl FnOnce(&str) -> String) -> File {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(slide.blob()).unwrap();
    let new = change(xml);
    assert_ne!(xml, new);
    slide.set_blob(new.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

fn replay(file: &File) -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(file.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap()
        .into_file()
}

#[test]
fn total_height_must_fit_the_frame() {
    let limit = litchi_drawingml::coordinate::MAX_EMU / 2;
    for height in [limit, limit + 1, 14_000_000_000_000] {
        let file = rewrite(&deck(), |xml| {
            xml.replace("h=\"370840\"", &format!("h=\"{height}\""))
        });
        assert_eq!(replay(&file).get(TABLE).is_ok(), height == limit);
    }
}
