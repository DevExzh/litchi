//! Classic worksheet array formulas at the unified edit boundary.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, create, open_bytes, props};

fn prop(book: &File, key: &str) -> Option<String> {
    book.get("/Sheet1/B1")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn inputs() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value") => 3})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value") => 5})
        .unwrap()
}

#[test]
fn range_owns_every_result_and_round_trips() {
    let book = inputs();
    let before = book.to_bytes().unwrap();
    let commit = book
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("arrayformula"), "A1:A2*2")
                    .prop(Key::wire("ref"), "B1:B2"),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let bytes = commit.file().to_bytes().unwrap();
    let book = open_bytes(bytes.clone()).unwrap();
    assert_eq!(prop(&book, "arrayformula").as_deref(), Some("true"));
    assert_eq!(prop(&book, "arrayref").as_deref(), Some("B1:B2"));
    assert_eq!(prop(&book, "formula").as_deref(), Some("A1:A2*2"));
    assert_eq!(book.query("cell[arrayformula=true]").unwrap().count(), 1);
    #[cfg(feature = "eval")]
    {
        assert_eq!(prop(&book, "cachedValue").as_deref(), Some("6"));
        assert_eq!(
            book.get("/Sheet1/B2")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("10")
        );
    }
    assert_eq!(
        book.set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula") => "A1:A2*2"}
        )
        .unwrap()
        .to_bytes()
        .unwrap(),
        bytes
    );
    for path in ["/Sheet1/B1", "/Sheet1/B2"] {
        assert!(book.set(path, props! {Key::wire("value") => 11}).is_err());
        assert!(book.remove(path).is_err());
        assert!(
            book.set(path, props! {Key::wire("arrayformula") => "1+2"})
                .is_err()
        );
    }
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(prop(copy.file(), "arrayref").as_deref(), Some("B1:B2"));
    }
    let changed = book
        .set(
            "/Sheet1/B1",
            props! {Key::wire("ref") => "B1:B2", Key::wire("arrayformula") => "SUM(A1:A2)"},
        )
        .unwrap();
    assert_eq!(prop(&changed, "formula").as_deref(), Some("SUM(A1:A2)"));
    assert_eq!(
        prop(&changed.remove("/Sheet1/B1:B2").unwrap(), "formula"),
        None
    );
    assert_eq!(
        prop(
            &changed
                .set("/Sheet1/B1:B2", props! {Key::wire("clear") => true})
                .unwrap(),
            "formula"
        ),
        None
    );
}

#[test]
fn scalar_array_and_conflicts() {
    let book = inputs()
        .set("/Sheet1/B1", props! {Key::wire("arrayformula") => "A1*2"})
        .unwrap();
    assert_eq!(prop(&book, "arrayref").as_deref(), Some("B1"));
    #[cfg(feature = "eval")]
    assert_eq!(prop(&book, "cachedValue").as_deref(), Some("6"));
    for conflict in [
        props! {Key::wire("arrayformula") => "A1", Key::wire("formula") => "A2"},
        props! {Key::wire("formula") => "A2", Key::wire("arrayformula") => "A1"},
    ] {
        assert!(book.set("/Sheet1/B1", conflict).is_err());
    }
}
