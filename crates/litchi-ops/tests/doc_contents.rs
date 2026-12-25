//! Tables of contents of binary Word documents.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::refresh::{Options, PageNumbers, Status};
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

fn reopened(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

/// The file after `json`, which undo takes back exactly.
fn run(file: &File, json: &str) -> File {
    let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    reopened(result.file())
}

/// Three chapters with a heading, a subheading and text each.
fn chapters() -> File {
    let mut file = create(FileFormat::Doc).unwrap();
    for (style, level) in [("Chapter", "0"), ("Part", "1")] {
        let props = [("name", style), ("outlineLvl", level)];
        file = file.add("/styles", node("style", &props)).unwrap().file;
    }
    for chapter in ["One", "Two", "Three"] {
        for (text, style) in [
            (chapter.to_owned(), "Chapter"),
            (format!("Part of {chapter}"), "Part"),
            ("Text".to_owned(), "Normal"),
        ] {
            let props = [("text", text.as_str()), ("style", style)];
            file = file.add("/body", node("paragraph", &props)).unwrap().file;
        }
    }
    file
}

#[test]
fn a_table_of_contents_lists_the_headings() {
    let file = chapters();
    let added = run(
        &file,
        r#"[{"command":"add","parent":"/body","type":"toc","props":{"title":"Contents"},"index":1}]"#,
    );
    assert_eq!(
        value(&added, "/body/p[2]", "style").as_deref(),
        Some("TOCHeading")
    );
    for (key, wanted) in [
        ("levels", "1-3"),
        ("hyperlinks", "true"),
        ("pageNumbers", "true"),
    ] {
        assert_eq!(value(&added, "/toc[1]", key).as_deref(), Some(wanted));
    }

    let required = Options::new().page_numbers(PageNumbers::Require);
    assert_eq!(
        added.refresh(&required).unwrap_err().code(),
        Code::RefreshFailed
    );
    let commit = added.refresh(&Options::new()).unwrap();
    assert_eq!(commit.value().missing_page_numbers(), 6);
    assert_eq!(commit.value().bookmarks(), 6);
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == added.to_bytes().unwrap());
    let listed = reopened(commit.file());
    assert_eq!(
        text(&listed, "/toc[1]"),
        "One\t\nPart of One\t\nTwo\t\nPart of Two\t\nThree\t\nPart of Three\t\n"
    );
    let tabs = value(&listed, "/body/p[4]", "tabs").unwrap();
    assert!(tabs.ends_with(":right:dot"), "{tabs}");
    let again = listed.refresh(&Options::new()).unwrap();
    assert!(again.patch().is_noop());
    assert_eq!(again.value().fields()[0].status(), Status::Unchanged);

    // A new heading joins the table, and a known page number stays.
    let paged = listed
        .set("/field[5]", Props::from_wire([("text", "7")]))
        .unwrap();
    let paged = paged
        .set("/body/p[10]", Props::from_wire([("text", "Start")]))
        .unwrap()
        .add(
            "/body",
            node("paragraph", &[("text", "Four"), ("style", "Chapter")]),
        )
        .unwrap()
        .file;
    let commit = paged.refresh(&Options::new()).unwrap();
    assert_eq!(commit.value().missing_page_numbers(), 6);
    assert!(
        text(commit.file(), "/toc[1]").contains("Part of One\t7\n"),
        "{}",
        text(commit.file(), "/toc[1]")
    );

    let removed = reopened(&commit.file().remove("/toc[1]").unwrap());
    assert_eq!(
        removed.get("/toc[1]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(text(&removed, "/body/p[2]"), "Start");
}

#[test]
fn the_switches_of_a_table_of_contents_change() {
    let file = chapters();
    let added = run(
        &file,
        r#"[
        {"command":"add","parent":"/body","type":"toc","props":{"levels":"1-1","pageNumbers":false}},
        {"command":"add","parent":"/body","type":"toc","props":{"hyperlinks":false}},
        {"command":"set","path":"/toc[2]","props":{"levels":"2-2"}}
    ]"#,
    );
    let both = added.refresh(&Options::new()).unwrap();
    let both = reopened(both.file());
    assert_eq!(text(&both, "/toc[1]"), "One\nTwo\nThree\n");
    assert_eq!(
        text(&both, "/toc[2]"),
        "Part of One\t\nPart of Two\t\nPart of Three\t\n"
    );
    let same = Props::from_wire([("levels", "2-2"), ("hyperlinks", "false")]);
    let same = both.set("/toc[2]", same).unwrap();
    assert!(same.to_bytes().unwrap() == both.to_bytes().unwrap());
    for (key, value, code) in [
        ("levels", "one", Code::InvalidValue),
        ("title", "x", Code::UnsupportedProperty),
        ("color", "red", Code::UnsupportedProperty),
    ] {
        let error = both
            .set("/toc[1]", Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!((error.code(), error.property_wire()), (code, Some(key)));
    }
}
