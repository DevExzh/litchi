//! Word shows labels only when the first item of a list names the list.
use super::{File, open_bytes, prop, props, regressions::document};
use litchi_ops::{BatchItem, BatchMode, Key, NewNode, Placement, Props, QueryArg};

fn xml(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

/// `1` for the item that names list 1, `=1` for one that continues it.
fn items(file: &File) -> String {
    xml(file)
        .split("<text:list ")
        .skip(1)
        .filter_map(|tag| {
            let tag = tag.split('>').next().unwrap();
            let at = tag.find("litchiList")?;
            let id = tag[at + 10..].split('"').next().unwrap();
            Some(match (tag.ends_with('/'), tag.contains("xml:id=")) {
                (true, _) => format!("empty{id}"),
                (_, true) => id.to_owned(),
                _ => format!("={id}"),
            })
        })
        .collect::<Vec<_>>()
        .join(" ")
}

fn ordered(paragraphs: &str) -> File {
    document("", paragraphs)
        .set(
            QueryArg::parse("//p").unwrap(),
            props! {Key::wire("listStyle") => "ordered"},
        )
        .unwrap()
}

/// The file as earlier versions wrote it.
fn anchored(file: &File) -> File {
    let mut out = xml(file);
    for id in 1..=9 {
        let named = format!(r#"xml:id="litchiList{id}""#);
        let Some(at) = out.find(&named) else { break };
        let tag = out[..at].rfind('<').unwrap();
        out.replace_range(
            at..at + named.len(),
            &format!(r#"text:continue-list="litchiList{id}""#),
        );
        out.insert_str(tag, &format!("<text:list {named}/>"));
    }
    open_bytes(out.into_bytes()).unwrap()
}

#[test]
fn the_first_item_names_the_list_wherever_items_go() {
    let three = ordered("<text:p>a</text:p><text:p>b</text:p><text:p>c</text:p>");
    assert_eq!(items(&three), "1 =1 =1");
    let none = three
        .set("/body/p[1]", props! {Key::wire("listStyle") => "none"})
        .unwrap();
    assert_eq!(items(&none), "1 =1");
    assert_eq!(prop(&none, "/body/p[1]", "listStyle"), None);
    let again = none
        .set("/body/p[1]", props! {Key::wire("listStyle") => "ordered"})
        .unwrap();
    assert_eq!(items(&again), "2 1 =1");
    assert_eq!(items(&three.remove("/body/p[1]").unwrap()), "1 =1");
    assert_eq!(
        items(&three.swap("/body/p[1]", "/body/p[3]").unwrap()),
        "1 =1 =1"
    );
    let moved = three
        .move_to("/body/p[3]", Placement::before("/body/p[1]").unwrap())
        .unwrap();
    assert_eq!(items(&moved), "1 =1 =1");
    let added = three
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("listStyle"), "bullet")
                .at(Placement::before("/body/p[1]").unwrap()),
        )
        .unwrap();
    assert_eq!(items(&added.file), "2 1 =1 =1");
    let bullet = three
        .set("/body/p[1]", props! {Key::wire("listStyle") => "bullet"})
        .unwrap();
    assert_eq!(items(&bullet), "2 1 =1");
}

#[test]
fn one_batch_names_the_list_once_and_undoes_exactly() {
    let file = ordered("<text:p>a</text:p><text:p>b</text:p><text:p>c</text:p>");
    let set = |path: &'static str, value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("listStyle", value)]));
        item
    };
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[1]".into());
    let edit = file
        .batch([set("/body/p[2]", "none"), remove], BatchMode::Atomic)
        .unwrap();
    assert_eq!(items(edit.file()), "1");
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    let back = file
        .batch(
            [set("/body/p[1]", "bullet"), set("/body/p[1]", "ordered")],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(
        prop(back.file(), "/body/p[1]", "listStyle").unwrap(),
        "ordered"
    );
    for path in ["/body/p[1]", "/body/p[2]"] {
        let same = file
            .set(path, props! {Key::wire("listStyle") => "ordered"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap(), "{path}");
    }
}

#[test]
fn files_with_an_empty_list_read_as_before_and_list_edits_repair_them() {
    let new = ordered("<text:p>a</text:p><text:p>b</text:p><text:p>c</text:p>");
    let old = anchored(&new);
    assert_eq!(items(&old), "empty1 =1 =1 =1");
    for i in 1..=3 {
        let path = format!("/body/p[{i}]");
        for key in ["listStyle", "numLevel", "start"] {
            assert_eq!(
                prop(&old, &path, key),
                prop(&new, &path, key),
                "{path} {key}"
            );
        }
    }
    // Neither an equal value nor another property touches the lists.
    let same = old
        .set("/body/p[1]", props! {Key::wire("listStyle") => "ordered"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), old.to_bytes().unwrap());
    let text = old
        .set("/body/p[2]", props! {Key::wire("text") => "B"})
        .unwrap();
    assert_eq!(items(&text), "empty1 =1 =1 =1");
    assert_eq!(items(&old.remove("/body/p[1]").unwrap()), "1 =1");
    let added = old
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("listStyle"), "ordered"),
        )
        .unwrap();
    assert_eq!(items(&added.file), "1 =1 =1 =1");
    let bullet = old
        .set("/body/p[3]", props! {Key::wire("listStyle") => "bullet"})
        .unwrap();
    assert_eq!(items(&bullet), "1 =1 2");
    let cleared = old
        .set(
            QueryArg::parse("//p").unwrap(),
            props! {Key::wire("listStyle") => "none"},
        )
        .unwrap();
    assert_eq!(items(&cleared), "");
}
