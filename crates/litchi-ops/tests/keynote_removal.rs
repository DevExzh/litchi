//! Slide object removal, including tables addressed in a different order from their stacking order.

#![cfg(feature = "keynote")]

use litchi_ops::{
    BatchItem, BatchMode, File, ItemResult, Key, NewNode, Placement, open_bytes, props,
};

const FIRST: &str = "/slide[1]/table[1]";
const SECOND: &str = "/slide[1]/table[2]";

fn fixture(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn name(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == "name")
        .unwrap()
        .to_string()
}

#[test]
fn remove_native_and_added_tables_in_either_order() {
    for source in [
        "table-discovery.key",
        "slide-table-read-native.key",
        "slide-table-merges-native.key",
    ] {
        let original = fixture(source);
        let file = original
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(Key::wire("name"), "Forecast")
                    .prop(Key::wire("data"), "Region,Q1;North,12"),
            )
            .unwrap()
            .file;
        for deck in [&file, &file.move_to(SECOND, Placement::Start).unwrap()] {
            for (path, surviving) in [(FIRST, SECOND), (SECOND, FIRST)] {
                let expected = name(deck, surviving);
                let commit = deck.edit(|edit| edit.remove(path)).unwrap();
                let result = reopen(commit.file());
                assert_eq!(result.query("table").unwrap().count(), 1);
                assert_eq!(name(&result, FIRST), expected);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    deck.to_bytes().unwrap()
                );
            }
        }
        let mut remove = BatchItem::new("remove");
        remove.path = Some(FIRST.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([remove.clone(), remove.clone()], mode).unwrap();
            assert!(
                commit
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
            assert_eq!(reopen(commit.file()).query("table").unwrap().count(), 0);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn removing_a_commented_table_keeps_the_comment_author() {
    let source = fixture("slide-table-read-native.key");
    let file = source
        .add(
            "/slide[1]",
            NewNode::wire("table")
                .prop(Key::wire("name"), "Forecast")
                .prop(Key::wire("data"), "Region,Q1;North,12"),
        )
        .unwrap()
        .file;
    let removed = file.remove(FIRST).unwrap();
    // A new comment resolves the author list that the old comment used.
    let commented = reopen(&removed)
        .set(
            "/slide[1]/table[1]/tr[1]/tc[1]",
            props! { Key::wire("comment") => "Checked" },
        )
        .unwrap();
    let cell = reopen(&commented);
    let comment = cell
        .get("/slide[1]/table[1]/tr[1]/tc[1]")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == "comment")
        .unwrap()
        .to_string();
    assert!(comment.contains("Checked"));
}
