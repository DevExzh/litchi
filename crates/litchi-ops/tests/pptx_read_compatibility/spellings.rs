//! Small producer variants with frozen opening, getter and display outcomes.
use super::*;
use std::io::{Cursor, Read, Write};

fn variant(name: &str, part: &str, change: impl FnOnce(&str) -> String) -> Vec<u8> {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name);
    let mut input = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut replace = Some(change);
    for i in 0..input.len() {
        let mut file = input.by_index(i).unwrap();
        let mut bytes = Vec::new();
        file.read_to_end(&mut bytes).unwrap();
        if file.name() == part {
            let new = replace.take().unwrap()(std::str::from_utf8(&bytes).unwrap());
            assert_ne!(bytes, new.as_bytes());
            bytes = new.into_bytes();
        }
        out.start_file(file.name(), zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&bytes).unwrap();
    }
    assert!(replace.is_none());
    out.finish().unwrap().into_inner()
}

fn owners(bytes: &[u8]) -> impl Iterator<Item = File> + '_ {
    [SourceMode::Auto, SourceMode::Eager]
        .into_iter()
        .map(move |mode| {
            open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap()
        })
}

fn display(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .map(|v| v.to_string())
}

const SHAPES: &str = "ooxml/pptx/shapes.pptx";
const SLIDE: &str = "ppt/slides/slide1.xml";

#[test]
fn local_property_namespaces_keep_cell_padding_readable() {
    let path = "/slide[1]/table[1]/tr[1]/tc[1]";
    for prefix in ["q:", ""] {
        let declaration = if prefix.is_empty() {
            "xmlns"
        } else {
            "xmlns:q"
        };
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen("<a:tcPr/>",&format!(r#"<{prefix}tcPr {declaration}="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n" marL="25400"/>"#),1)
        });
        for file in owners(&bytes) {
            assert_eq!(display(&file, path, "padding.left").as_deref(), Some("2pt"));
            let changed = file
                .set(
                    path,
                    litchi_ops::props! {litchi_ops::Key::wire("padding.left")=>"4pt"},
                )
                .unwrap();
            assert_eq!(
                display(&changed, path, "padding.left").as_deref(),
                Some("4pt")
            );
        }
    }
}
