//! Comments and volatility of defined names.

use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{Code, Key, PropValue, open_bytes};

const NAME: &str = "/namedrange[1]";

#[test]
fn comments_are_added_changed_and_cleared() {
    let file = workbook()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("comment"), "first \u{1f600} note")
                .prop(Key::wire("name"), "Total")
                .prop(Key::wire("ref"), "Sheet1!$A$1"),
        )
        .unwrap()
        .file;
    let source = file.to_bytes().unwrap();
    for eager in [true, false] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, NAME, "comment").as_deref(),
            Some("first \u{1f600} note")
        );
        assert_eq!(prop(&file, NAME, "volatile"), None);
        let same = file
            .set(
                NAME,
                props! {Key::wire("comment") => "first \u{1f600} note"},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), source);
        for both in [
            props! {Key::wire("ref") => "Sheet1!$B$2", Key::wire("comment") => "second"},
            props! {Key::wire("comment") => "second", Key::wire("ref") => "Sheet1!$B$2"},
        ] {
            let edit = file.edit(|tx| tx.set(NAME, both)).unwrap();
            let changed = reopen(edit.file(), eager);
            assert_eq!(prop(&changed, NAME, "comment").as_deref(), Some("second"));
            assert!(prop(&changed, NAME, "ref").unwrap().contains("$B$2"));
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), source);
        }
        let moved = file
            .set(NAME, props! {Key::wire("ref") => "Sheet1!$C$3"})
            .unwrap();
        assert_eq!(
            prop(&moved, NAME, "comment").as_deref(),
            Some("first \u{1f600} note")
        );
        let cleared = file
            .set(NAME, props! {Key::wire("comment") => PropValue::Null})
            .unwrap();
        assert_eq!(prop(&reopen(&cleared, eager), NAME, "comment"), None);
        let error = file
            .set(
                NAME,
                props! {Key::wire("comment") => "x".repeat(256).as_str()},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn names_that_recalculate_are_volatile() {
    let mut book = litchi_xlsb::builder::Builder::new();
    book.add_worksheet(litchi_xlsb::builder::Worksheet::new("Sheet1"));
    // RAND(), as a function call without arguments.
    book.add_named_range(
        litchi_xlsb::named_ranges::Definition::new("Moving".into(), None)
            .with_formula(vec![0x21, 0x3F, 0x00]),
    );
    let file = open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(prop(&file, NAME, "volatile").as_deref(), Some("true"));
    let error = file
        .set(NAME, props! {Key::wire("volatile") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("volatile"));
}
