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

#[test]
fn skipped_drawings_report_the_first_path_and_the_remaining_count() {
    let mut file = deck();
    for _ in 0..3 {
        file = file
            .add(
                SLIDE,
                NewNode::wire("picture")
                    .prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo="),
            )
            .unwrap()
            .file;
    }
    let file = rewrite(&file, |xml| xml.replace("r:embed=\"", "r:embed=\"missing"));
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|e| e.message().contains("picture"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(
        warnings[0].message().contains("/slide[1]/picture[1]")
            && warnings[0].message().contains("and 2 more")
    );
}
#[test]
fn linked_shapes_retain_the_table_on_each_commit() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("text"), "Note"),
        )
        .unwrap()
        .file;
    let make = |copies| {
        rewrite(&file, |xml| {
            let start = xml.find("<p:sp ").unwrap();
            let end = xml.find("</p:sp>").unwrap() + 7;
            let shapes = (0..copies)
                .map(|i| xml[start..end].replace(r#"id="3""#, &format!(r#"id="{}""#, i + 3)))
                .collect::<String>();
            xml.replace(&xml[start..end], &shapes)
                .replace(">a<", &format!(">{}<", "x".repeat(1 << 20)))
        })
    };
    let has_table = |file: &File| {
        file.dump()
            .unwrap()
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("table"))
    };
    assert!(has_table(&make(100)));
    let above = make(140);
    assert!(!has_table(&above));
    assert!(replay(&above).get("/slide[1]/shape[140]").is_ok());
}

#[test]
fn an_oversized_table_does_not_discard_its_neighbour() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("table")
                .prop(Key::wire("data"), "keep")
                .prop(Key::wire("name"), "Small"),
        )
        .unwrap()
        .file;
    let file = rewrite(&file, |xml| {
        ["a", "b", "c", "d"]
            .into_iter()
            .fold(xml.to_owned(), |xml, v| {
                xml.replace(&format!(">{v}<"), &format!(">{}<", "x".repeat(5 << 18)))
            })
    });
    let output = replay(&file);
    assert_eq!(
        output
            .get("/slide[1]/table[1]/tr[1]/tc[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("keep")
    );
}
