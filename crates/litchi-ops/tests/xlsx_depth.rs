//! Worksheet edits shared by Excel's two package formats.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, OpenOptions, SourceMode, props};

const EXCEL: [FileFormat; 2] = [FileFormat::Xlsx, FileFormat::Xlsb];

fn reopen(file: &File, mode: SourceMode) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(mode),
    )
    .unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn moving_a_note_by_its_anchor_preserves_its_body_and_rejects_collisions() {
    let path = "/Sheet1/comment[1]";
    for format in EXCEL {
        let mut file = litchi_ops::create(format).unwrap();
        for cell in ["B3", "D8"] {
            file = file
                .add(
                    "/Sheet1",
                    NewNode::wire("comment")
                        .prop(Key::wire("ref"), cell)
                        .prop(Key::wire("text"), "Review")
                        .prop(Key::wire("author"), "Taylor"),
                )
                .unwrap()
                .file;
        }
        let set = |f: &File, target: &str| f.set(path, props! {Key::wire("anchoredTo") => target});
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = reopen(&file, mode);
            let before = file.to_bytes().unwrap();
            assert_eq!(
                set(&file, "/Sheet1/B3").unwrap().to_bytes().unwrap(),
                before
            );
            for invalid in ["/Other/B2", "/Sheet1/D8", "D1", "/Sheet1/A0"] {
                assert!(set(&file, invalid).is_err());
            }
            let moved = set(&file, "/Sheet1/C4").unwrap();
            let read = reopen(&moved, mode);
            assert_eq!(
                property(&read, path, "anchoredTo").as_deref(),
                Some("/Sheet1/C4")
            );
            assert_eq!(property(&read, path, "text").as_deref(), Some("Review"));
            assert_eq!(property(&read, path, "author").as_deref(), Some("Taylor"));
            assert_eq!(file.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn visibility_selects_all_three_native_states() {
    for format in EXCEL {
        let file = litchi_ops::create(format).unwrap();
        let mut book = file
            .add(
                "/",
                NewNode::wire("sheet").prop(Key::wire("name"), "Second"),
            )
            .unwrap()
            .file;
        for state in ["veryHidden", "hidden", "visible"] {
            book = book
                .set("/Second", props! {Key::wire("visibility") => state})
                .unwrap();
            let read = reopen(&book, SourceMode::Auto);
            assert_eq!(
                property(&read, "/Second", "visibility").as_deref(),
                (state != "visible").then_some(state)
            );
        }
        assert!(
            book.set(
                "/Second",
                props! {Key::wire("visibility") => "hidden", Key::wire("hidden")=>false}
            )
            .is_err()
        );
    }
}
