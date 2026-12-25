//! Footnotes, endnotes and manual breaks of binary Word documents.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, batch, create, open_bytes};

fn node(kind: &str, props: &[(&str, &str)]) -> NewNode<'static> {
    props
        .iter()
        .fold(NewNode::wire(kind.to_owned()), |node, (key, value)| {
            node.prop(Key::wire((*key).to_owned()), (*value).to_owned())
        })
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

/// The file after `json`, which undo takes back exactly.
fn run(file: &File, json: &str) -> File {
    let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

#[test]
fn notes_are_added_changed_and_removed() {
    let empty = create(FileFormat::Doc).unwrap();
    let file = run(
        &empty,
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"Head"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Text"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"Second","align":"center","bold":true}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"First"},"index":0},
        {"command":"add","parent":"/body/p[2]/r[2]","type":"endnote","props":{"text":"End","direction":"rtl"}},
        {"command":"set","path":"/footnote[1]","props":{"text":"Changed – é","align":"right","italic":true}}
    ]"#,
    );
    assert_eq!(text(&file, "/footnote[1]"), "Changed – é");
    assert_eq!(text(&file, "/footnote[2]"), "Second");
    assert_eq!(text(&file, "/endnote[1]"), "End");
    assert_eq!(text(&file, "/header[1]"), "Head");
    for (path, key, wanted) in [
        ("/footnote[1]/p[1]", "align", "right"),
        ("/footnote[1]", "italic", "true"),
        ("/footnote[2]/p[1]", "align", "center"),
        ("/footnote[2]", "bold", "true"),
        ("/endnote[1]/p[1]", "direction", "rtl"),
    ] {
        assert_eq!(value(&file, path, key).as_deref(), Some(wanted), "{path}");
    }
    let same = Props::from_wire([("text", "Changed – é"), ("align", "right")]);
    let same = file.set("/footnote[1]", same).unwrap();
    assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());

    let left = run(
        &file,
        r#"[
        {"command":"remove","path":"/footnote[1]"},
        {"command":"remove","path":"/endnote[1]"}
    ]"#,
    );
    assert_eq!(text(&left, "/footnote[1]"), "Second");
    assert!(left.get("/endnote[1]").is_err());
    let none = run(&left, r#"[{"command":"remove","path":"/footnote[1]"}]"#);
    assert_eq!(text(&none, "/body/p[2]"), "Text");
    assert_eq!(text(&none, "/header[1]"), "Head");
}

#[test]
fn a_note_names_what_it_refuses() {
    let file = create(FileFormat::Doc).unwrap();
    for (props, code, key) in [
        (&[("bold", "true")][..], Code::MissingProperty, "text"),
        (
            &[("text", "x"), ("color", "red")],
            Code::UnsupportedProperty,
            "color",
        ),
        (
            &[("text", "x"), ("align", "up")],
            Code::InvalidValue,
            "align",
        ),
    ] {
        let error = file.add("/body/p[1]", node("footnote", props)).unwrap_err();
        assert_eq!((error.code(), error.property_wire()), (code, Some(key)));
    }
    let error = file
        .add("/body", node("endnote", &[("text", "x")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

#[test]
fn breaks_are_nodes_of_their_paragraph() {
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Text"}},
        {"command":"add","parent":"/body/p[2]","type":"pagebreak","props":{}},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{"type":"column"},"index":0},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{"type":"line"}}
    ]"#,
    );
    for (index, wanted) in ["column", "page", "textWrapping"].into_iter().enumerate() {
        let path = format!("/body/p[2]/break[{}]", index + 1);
        assert_eq!(value(&file, &path, "breakType").as_deref(), Some(wanted));
    }
    let left = run(
        &file,
        r#"[{"command":"remove","path":"/body/p[2]/break[1]"}]"#,
    );
    assert_eq!(text(&left, "/body/p[2]"), "Text\n\n");
    let file = left
        .add("/", node("header", &[("text", "Head")]))
        .unwrap()
        .file;
    let page = [("type", "page")];
    let error = file
        .add("/header[1]/p[1]", node("break", &page))
        .unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::UnsupportedProperty, Some("type"))
    );
    let line = [("type", "line")];
    let added = file.add("/header[1]/p[1]", node("break", &line)).unwrap();
    assert_eq!(added.path.to_string(), "/header[1]/p[1]/break[1]");
    let error = added
        .file
        .set(
            "/header[1]/p[1]/break[1]",
            Props::from_wire([("breakType", "page")]),
        )
        .unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::UnsupportedProperty, Some("breakType"))
    );
}

#[test]
fn a_break_changes_its_type_in_place() {
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"One"}},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{"breakType":"column"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"two","bold":true}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"Note"}},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{"type":"line"}}
    ]"#,
    );
    let path = "/body/p[2]/break[1]";
    for (index, same) in [(1, "column"), (2, "line"), (2, "textWrapping")] {
        let path = format!("/body/p[2]/break[{index}]");
        let kept = file
            .set(path.as_str(), Props::from_wire([("breakType", same)]))
            .unwrap();
        assert!(kept.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
    let set = |file: &File, kind: &str| {
        run(
            file,
            &format!(r#"[{{"command":"set","path":"{path}","props":{{"breakType":"{kind}"}}}}]"#),
        )
    };
    for (kind, wanted) in [("page", "page"), ("line", "textWrapping")] {
        let changed = set(&file, kind);
        assert_eq!(value(&changed, path, "breakType").as_deref(), Some(wanted));
        assert_eq!(text(&changed, "/body/p[2]"), text(&file, "/body/p[2]"));
        assert_eq!(text(&changed, "/footnote[1]"), "Note");
        assert_eq!(changed.query("break").unwrap().count(), 2);
    }
    let error = file
        .set(path, Props::from_wire([("type", "page")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let both = [("type", "page"), ("breakType", "line")];
    let error = file.add("/body/p[2]", node("break", &both)).unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::InvalidValue, Some("breakType"))
    );
}

#[test]
fn the_mark_of_a_section_is_no_break() {
    // The mark between the sections is the character of a page break.
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ole/doc/FloatingPictures.doc"
    );
    let file = litchi_ops::open(path).unwrap();
    assert_eq!(file.query("section").unwrap().count(), 2);
    assert_eq!(file.query("break").unwrap().count(), 0);
}

#[test]
fn a_footnote_replaces_the_last_one_of_a_word_file() {
    let source = include_bytes!("../../../test-data/ole/doc/inline-endnote-and-footnote.doc");
    let file = run(
        &open_bytes(source.to_vec()).unwrap(),
        r#"[{"command":"remove","path":"/footnote[1]"}]"#,
    );
    let file = run(
        &file,
        r#"[{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"New"}}]"#,
    );
    assert_eq!(text(&file, "/footnote[1]"), "New");
    assert_eq!(text(&file, "/endnote[1]").trim(), "This is an endnote");
}
