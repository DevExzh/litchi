use super::{FIRST, Key, Props, create, prop, reopen};
use crate::{File, NewNode, Placement, body_texts, text};

fn sections() -> File {
    let mut doc = create(litchi_core::FileFormat::Doc).unwrap();
    for (kind, key, value) in [
        ("paragraph", "text", "before"),
        ("section", "marginLeft", "40pt"),
        ("paragraph", "text", "middle"),
        ("section", "marginLeft", "50pt"),
        ("paragraph", "text", "after"),
    ] {
        doc = doc
            .add("/body", NewNode::wire(kind).prop(Key::wire(key), value))
            .unwrap()
            .file;
    }
    for (parent, kind, content) in [
        (FIRST, "header", "one"),
        (FIRST, "footer", "linked"),
        ("/section[2]", "header", "two"),
    ] {
        doc = doc
            .add(parent, NewNode::wire(kind).prop(Key::wire("text"), content))
            .unwrap()
            .file;
    }
    doc
}

#[test]
fn removal_keeps_the_following_layout_and_its_owned_and_linked_stories() {
    let doc = sections();
    let change = doc.edit(|tx| tx.remove(FIRST)).unwrap();
    let after = reopen(change.file());
    assert_eq!(prop(&after, FIRST, "marginLeft").as_deref(), Some("50pt"));
    assert_eq!(text(&after, "/header[1]"), "two");
    assert!(after.get("/header[2]").is_err());
    assert_eq!(text(&after, "/footer[1]"), "linked");
    assert_eq!(body_texts(&after).join(""), "beforemiddle\nafter");
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
    assert!(after.remove("/section[2]").is_err());
    assert!(after.remove("/body/section[1]").is_err());
    let last = after.remove(FIRST).unwrap();
    assert_eq!(text(&last, "/header[1]"), "two");
    assert_eq!(text(&last, "/footer[1]"), "linked");
    assert_eq!(body_texts(&last).join(""), "beforemiddleafter");
}

#[test]
fn moving_across_another_break_preserves_both_layouts_and_final_header() {
    let doc = sections();
    let change = doc
        .edit(|tx| tx.move_to(FIRST, Placement::before("/body/p[6]")?))
        .unwrap();
    let after = reopen(change.file());
    assert_eq!(body_texts(&after).join(""), "beforemiddle\n\nafter");
    assert_eq!(prop(&after, FIRST, "marginLeft").as_deref(), Some("50pt"));
    assert_eq!(
        prop(&after, "/section[2]", "marginLeft").as_deref(),
        Some("40pt")
    );
    for (i, expected) in ["two", "one", "two"].into_iter().enumerate() {
        assert_eq!(text(&after, &format!("/header[{}]", i + 1)), expected);
    }
    assert_eq!(text(&after, "/footer[1]"), "linked");
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
    let moved = after
        .move_to("/section[2]", Placement::after("/body/p[1]").unwrap())
        .unwrap();
    assert_eq!(body_texts(&moved).join(""), "\nbeforemiddle\nafter");
    assert!(after.move_to("/section[3]", Placement::Start).is_err());
    assert_eq!(
        doc.move_to(FIRST, Placement::before("/body/p[3]").unwrap())
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
}

#[test]
fn removing_a_break_keeps_the_page_break_beside_it() {
    let doc = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .set("/body/p[1]", Props::from_wire([("text", "page")]))
        .unwrap()
        .add("/body/p[1]", NewNode::wire("pagebreak"))
        .unwrap()
        .file
        .add("/", NewNode::wire("section"))
        .unwrap()
        .file;
    let after = reopen(&doc.remove(FIRST).unwrap());
    assert_eq!(
        prop(&after, "/body/p[1]/break[1]", "breakType").as_deref(),
        Some("page")
    );
    assert!(after.get("/section[2]").is_err());
}

#[test]
fn replay_preserves_each_break_layout_and_own_story() {
    let doc = sections()
        .set(
            FIRST,
            Props::from_wire([
                ("columns", "2"),
                ("type", "continuous"),
                ("titlePage", "true"),
            ]),
        )
        .unwrap()
        .set(
            "/section[2]",
            Props::from_wire([
                ("pageStart", "7"),
                ("orientation", "landscape"),
                ("vAlign", "center"),
            ]),
        )
        .unwrap()
        .set("/section[3]", Props::from_wire([("marginRight", "45pt")]))
        .unwrap()
        .add(
            FIRST,
            NewNode::wire("header")
                .prop(Key::wire("type"), "first")
                .prop(Key::wire("text"), "title"),
        )
        .unwrap()
        .file;
    let back = crate::layout::replay(&doc);
    for path in [FIRST, "/section[2]", "/section[3]"] {
        for key in [
            "type",
            "columns",
            "pageStart",
            "orientation",
            "vAlign",
            "marginLeft",
            "marginRight",
            "titlePage",
        ] {
            assert_eq!(
                prop(&back, path, key),
                prop(&doc, path, key),
                "{path} {key}"
            );
        }
    }
    for path in ["/header[1]", "/header[2]", "/header[3]", "/footer[1]"] {
        assert_eq!(text(&back, path), text(&doc, path));
    }
}

#[test]
fn page_and_column_break_types_replay_beside_a_section() {
    let mut doc = create(litchi_core::FileFormat::Doc).unwrap();
    for kind in ["column", "page"] {
        doc = doc
            .add(
                "/body/p[1]",
                NewNode::wire("pagebreak").prop(Key::wire("type"), kind),
            )
            .unwrap()
            .file;
    }
    let doc = doc.add("/body", NewNode::wire("section")).unwrap().file;
    let copy = crate::layout::replay(&doc);
    for (path, kind) in [
        ("/body/p[1]/pagebreak[1]", "column"),
        ("/body/p[1]/pagebreak[2]", "page"),
    ] {
        assert_eq!(prop(&copy, path, "breakType").as_deref(), Some(kind));
    }
    assert!(copy.get("/body/p[2]/pagebreak[1]").is_err());
}
