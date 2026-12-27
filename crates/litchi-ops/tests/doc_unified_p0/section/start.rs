//! The paragraph that a section break leaves behind it takes the next text,
//! so that Word shows no blank line, as with DOCX.

use super::{Key, Props, create, open_bytes, prop, reopen};
use crate::{File, NewNode, Placement, body_texts, text};
use litchi_ops::{BatchItem, BatchMode, Code};

fn add(doc: &File, kind: &'static str, props: &[(&'static str, &'static str)]) -> (File, String) {
    let mut node = NewNode::wire(kind);
    for &(key, value) in props {
        node = node.prop(Key::wire(key), value);
    }
    let added = doc.add("/body", node).unwrap();
    (reopen(&added.file), added.path.to_string())
}

fn after_break(props: &[(&'static str, &'static str)]) -> (File, String) {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let doc = doc
        .set("/body/p[1]", Props::from_wire([("text", "one")]))
        .unwrap();
    let doc = add(&doc, "section", &[("columns", "2")]).0;
    add(&doc, "paragraph", props)
}

fn undo(
    before: &File,
    run: impl FnOnce(&mut litchi_ops::transaction::Edit) -> litchi_ops::Result<()>,
) -> File {
    let change = before.edit(run).unwrap();
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before.to_bytes().unwrap()
    );
    reopen(change.file())
}

#[test]
fn the_first_text_takes_the_place_behind_the_break() {
    let (doc, path) = after_break(&[("text", "two")]);
    assert_eq!(path, "/body/p[2]");
    let (doc, path) = add(&doc, "paragraph", &[("text", "three")]);
    assert_eq!(path, "/body/p[3]");
    assert_eq!(body_texts(&doc), ["one", "\ntwo", "three"]);

    // A paragraph without text is a wanted blank line.
    let (doc, path) = after_break(&[]);
    assert_eq!(path, "/body/p[3]");
    assert_eq!(body_texts(&doc), ["one", "\n", ""]);
}

#[test]
fn formatting_stays_off_the_break() {
    let (doc, path) = after_break(&[
        ("text", "two"),
        ("size", "40pt"),
        ("align", "center"),
        ("markRPr.italic", "true"),
    ]);
    assert_eq!(prop(&doc, &path, "align").as_deref(), Some("center"));
    assert_eq!(prop(&doc, "/body/p[2]/r[1]", "size"), None);
    assert_eq!(
        prop(&doc, "/body/p[2]/r[2]", "size").as_deref(),
        Some("40pt")
    );
    let doc = undo(&doc, |tx| {
        tx.set(
            "/body/p[2]",
            Props::from_wire([("style", "Normal"), ("bold", "true"), ("keepNext", "true")]),
        )
        .map(drop)
    });
    assert_eq!(
        prop(&doc, "/body/p[2]/r[2]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&doc, "/body/p[2]/r[1]", "bold"), None);
    let refused = doc.set("/body/p[2]/r[1]", Props::from_wire([("text", "X")]));
    assert_eq!(refused.unwrap_err().code(), Code::UnsupportedCapability);
}

#[test]
fn text_behind_the_break_can_be_replaced_removed_and_moved() {
    let doc = after_break(&[("text", "two")]).0;
    // The value that a read reports changes nothing.
    let same = doc
        .set("/body/p[2]", Props::from_wire([("text", "\ntwo")]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), doc.to_bytes().unwrap());
    let set = undo(&doc, |tx| {
        tx.set("/body/p[2]", Props::from_wire([("text", "new text")]))
            .map(drop)
    });
    assert_eq!(body_texts(&set), ["one", "\nnew text"]);

    let empty = undo(&doc, |tx| tx.remove("/body/p[2]").map(drop));
    assert_eq!(body_texts(&empty), ["one", "\n"]);
    assert!(empty.remove("/body/p[2]").is_err());
    let filled = empty
        .set("/body/p[2]", Props::from_wire([("text", "again")]))
        .unwrap();
    assert_eq!(body_texts(&reopen(&filled)), ["one", "\nagain"]);

    let moved = undo(&doc, |tx| {
        tx.move_to("/body/p[2]", Placement::Start).map(drop)
    });
    assert_eq!(body_texts(&moved), ["two", "one", "\n"]);

    let longer = add(&doc, "paragraph", &[("text", "three")]).0;
    let removed = undo(&longer, |tx| tx.remove("/body/p[2]").map(drop));
    assert_eq!(body_texts(&removed), ["one", "\nthree"]);
    assert_eq!(
        prop(&removed, "/section[1]", "columns").as_deref(),
        Some("2")
    );
}

#[test]
fn swapped_paragraphs_take_the_section_of_each_other() {
    let doc = after_break(&[("text", "two")]).0;
    let doc = add(&doc, "paragraph", &[("text", "three")]).0;
    let doc = add(&doc, "section", &[]).0;
    let doc = add(&doc, "paragraph", &[("text", "four")]).0;
    for (left, right, expected) in [
        (1, 2, ["two", "\none", "three", "\nfour"]),
        (2, 3, ["one", "\nthree", "two", "\nfour"]),
        (3, 4, ["one", "\ntwo", "four", "\nthree"]),
        (4, 2, ["one", "\nfour", "three", "\ntwo"]),
    ] {
        let (left, right) = (format!("/body/p[{left}]"), format!("/body/p[{right}]"));
        let swapped = undo(&doc, |tx| tx.swap(left.as_str(), right.as_str()).map(drop));
        assert_eq!(body_texts(&swapped), expected);
        assert!(swapped.get("/section[3]").is_ok());
    }
}

#[test]
fn grouped_additions_match_single_ones() {
    let mut items = Vec::new();
    for (kind, value) in [
        ("section", None),
        ("paragraph", Some("two")),
        ("paragraph", Some("three")),
        ("section", None),
        ("paragraph", Some("four")),
    ] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some(kind.into());
        item.props = value.map(|text| Props::from_wire([("text", text)]));
        items.push(item);
    }
    let mut item = BatchItem::new("set");
    item.path = Some("/body/p[4]/r[1]".into());
    item.props = Some(Props::from_wire([("bold", "true")]));
    items.push(item);
    let source = create(litchi_core::FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source.batch(&items, mode).unwrap();
        let saved = reopen(result.file());
        assert_eq!(body_texts(&saved), ["", "\ntwo", "three", "\nfour"]);
        assert_eq!(
            prop(&saved, "/body/p[4]/r[2]", "bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn fields_take_the_place_and_page_breaks_do_not_open_one() {
    let doc = add(&after_break(&[]).0, "section", &[]).0;
    let (doc, path) = add(&doc, "field", &[("fieldType", "page")]);
    assert!(path.starts_with("/body/p[4]/"), "{path}");
    assert_eq!(text(&doc, "/body/p[3]"), "");

    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let doc = doc
        .add("/body/p[1]", NewNode::wire("pagebreak"))
        .unwrap()
        .file;
    let (doc, path) = add(&doc, "paragraph", &[("text", "two")]);
    assert_eq!(path, "/body/p[2]");
    assert!(
        doc.set("/body/p[1]", Props::from_wire([("bold", "true")]))
            .is_err()
    );
}

#[test]
fn word_files_accept_edits_behind_a_break() {
    let bytes =
        include_bytes!("../../../../../test-data/microsoft-office/word/word-master-native.doc");
    let doc = open_bytes(bytes.to_vec()).unwrap();
    let path = "/body/p[3]";
    let before = text(&doc, path);
    assert!(before.starts_with('\n'));
    let doc = undo(&doc, |tx| {
        tx.set(
            path,
            Props::from_wire([("align", "center"), ("italic", "true")]),
        )
        .map(drop)
    });
    assert_eq!(text(&doc, path), before);
    assert_eq!(prop(&doc, path, "align").as_deref(), Some("center"));
}
