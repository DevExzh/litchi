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
    let doc = sections()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "end"),
        )
        .unwrap()
        .file;
    let change = doc
        .edit(|tx| tx.move_to(FIRST, Placement::before("/body/p[5]")?))
        .unwrap();
    let after = reopen(change.file());
    assert_eq!(body_texts(&after).join(""), "beforemiddle\nafter\nend");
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
    assert_eq!(body_texts(&moved).join(""), "\nbeforemiddle\nafterend");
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

#[test]
fn replay_keeps_implicit_side_margins_implicit() {
    let doc = sections();
    let dump = doc.dump().unwrap();
    let wire = serde_json::to_value(dump.items()).unwrap();
    let first = wire
        .as_array()
        .unwrap()
        .iter()
        .find(|item| item["type"] == "section")
        .unwrap();
    assert_eq!(first["props"]["marginLeft"], "40pt");
    assert!(first["props"].get("marginRight").is_none());
}

#[test]
fn formatted_text_after_a_section_break_uses_the_following_paragraph_style() {
    let doc = crate::open_bytes(
        include_bytes!("../../../../../test-data/poi/test-data/document/Bug53453Section.doc")
            .to_vec(),
    )
    .unwrap();
    let dump = doc.dump().unwrap();
    let result = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
    let back = reopen(result.file());
    assert_eq!(body_texts(&doc), body_texts(&back));
    assert_eq!(prop(&back, "/section[2]", "columns").as_deref(), Some("3"));
    assert_eq!(
        prop(&back, "/body/p[2]/r[1]", "size.cs"),
        prop(&doc, "/body/p[2]/r[1]", "size.cs")
    );
}

#[test]
fn trailing_breaks_replay_together_inside_the_history_budget() {
    use litchi_ops::{BatchItem, BatchMode};
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let sections = (1..=646).map(|n| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some("section".into());
        item.props = Some(Props::new().with(Key::wire("pageStart"), n.to_string()));
        item
    });
    let source = blank.batch(sections, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let copy = reopen(result.file());
    assert_eq!(
        prop(&copy, "/section[646]", "pageStart").as_deref(),
        Some("646")
    );
    assert_eq!(body_texts(&copy), body_texts(source.file()));
    assert!(result.diagnostics().commits() <= 2);
}

#[test]
fn moving_after_a_paragraph_stops_before_the_next_table() {
    let doc = crate::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-tables-layout.doc")
            .to_vec(),
    )
    .unwrap();
    for (placement, end) in [
        (Placement::after("/body/p[3]").unwrap(), 86),
        (Placement::before("/body/p[4]").unwrap(), 234),
    ] {
        let moved = doc.move_to(FIRST, placement).unwrap();
        let saved = litchi_doc::Package::from_bytes(&moved.to_bytes().unwrap()).unwrap();
        assert_eq!(saved.document().sections()[0].end_cp, end);
    }
}
