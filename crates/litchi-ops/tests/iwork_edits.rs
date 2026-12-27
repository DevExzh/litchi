//! Identity and locality of native iWork edits.

#![cfg(all(feature = "keynote", feature = "numbers", feature = "pages"))]

use litchi_ops::{File, PropValue, Props, open_bytes};

fn fixture(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn unchanged(file: &File, path: &str, props: Props<'_>) {
    let commit = file.edit(|tx| tx.set(path, props)).unwrap();
    assert!(commit.patch().is_noop(), "{path}");
    assert!(
        commit.file().to_bytes().unwrap() == file.to_bytes().unwrap(),
        "{path}"
    );
}

#[test]
fn cell_comments_with_one_author_are_independent() {
    for (source, first, second) in [
        (
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[1]/tc[1]",
            "/slide[1]/table[1]/tr[2]/tc[2]",
        ),
        (
            "numbers/basic.numbers",
            "/sheet[1]/table[1]/A1",
            "/sheet[1]/table[1]/B2",
        ),
    ] {
        let mut file = fixture(source);
        for path in [first, second] {
            file = file
                .set(path, Props::from_wire([("comment", "same")]))
                .unwrap();
        }
        for (target, other) in [(first, second), (second, first)] {
            unchanged(&file, target, Props::from_wire([("comment", "same")]));
            let replaced = file
                .set(target, Props::from_wire([("comment", "different")]))
                .unwrap();
            assert_eq!(
                property(&replaced, target, "comment").as_deref(),
                Some("different")
            );
            for start in [&file, &replaced] {
                let clear = start
                    .edit(|tx| tx.set(target, Props::from_wire([("comment", PropValue::Null)])))
                    .unwrap();
                let reopened = open_bytes(clear.file().to_bytes().unwrap()).unwrap();
                assert_eq!(property(&reopened, target, "comment"), None);
                assert_eq!(
                    property(&reopened, other, "comment").as_deref(),
                    Some("same")
                );
                let undo = clear.patch().inverse().apply(&reopened).unwrap();
                assert!(undo.to_bytes().unwrap() == start.to_bytes().unwrap());
            }
        }
    }
}
