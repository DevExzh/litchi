//! Main-story tracked insertions, reviewed through the ordinary revision API.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, OpenOptions, Placement, Props, SourceMode};

fn node<'a>(kind: &'a str, text: &'a str) -> NewNode<'a> {
    NewNode::wire(kind).prop(Key::wire("text"), text)
}

fn value(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key} on {path}"))
        .to_string()
}

fn review(file: &File, action: &str) -> File {
    let out = file
        .set("/revision", Props::from_wire([("action", action)]))
        .unwrap();
    assert_eq!(out.query("revision").unwrap().count(), 0);
    litchi_ops::open_bytes(out.to_bytes().unwrap()).unwrap()
}

fn seed(mode: SourceMode) -> File {
    let original = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            node("p", "original").prop(Key::wire("align"), "right"),
        )
        .unwrap()
        .file;
    litchi_ops::open_bytes_with(
        original.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(mode),
    )
    .unwrap()
}

#[test]
fn paragraph_insertion_keeps_the_surviving_mark_and_replays() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        for at in [Placement::End, Placement::Start] {
            let file = seed(mode);
            let plain = node("p", "inserted").prop(Key::wire("bold"), true).at(at);
            let expected = file.add("/body", plain.clone()).unwrap().file;
            let tracked = plain
                .prop(Key::wire("revision.author"), "A & B")
                .prop(Key::wire("revision.date"), "2026-05-25T10:45:00Z")
                .prop(Key::wire("revision.id"), 9001);
            let commit = file.edit(|tx| tx.add("/body", tracked)).unwrap();
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(file.to_bytes().unwrap(), restored.to_bytes().unwrap());
            let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            let dump = saved.dump().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let rebuilt = litchi_ops::create(FileFormat::Docx)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
                for actual in [&saved, rebuilt.file()] {
                    assert_eq!(actual.query("revision[@type=ins]").unwrap().count(), 2);
                    let id = "/revision[@id=9001]";
                    assert_eq!(value(actual, id, "author"), "A & B");
                    assert_eq!(value(actual, id, "date"), "2026-05-25T10:45:00Z");
                    assert_eq!(value(actual, id, "text"), "inserted");
                    let accepted = review(actual, "accept");
                    assert_eq!(accepted.text().unwrap(), expected.text().unwrap());
                    assert_eq!(
                        value(&accepted, &format!("{}/r[1]", commit.value()), "bold"),
                        "true"
                    );
                    let rejected = review(actual, "reject");
                    assert_eq!(rejected.text().unwrap(), file.text().unwrap());
                    assert_eq!(rejected.query("paragraph").unwrap().count(), 1);
                    assert_eq!(value(&rejected, "/body/p[1]", "align"), "right");
                }
            }
        }
    }
}

#[test]
fn same_author_runs_stay_visible_and_undo_together() {
    let file = seed(SourceMode::Auto);
    let input=br#"[
      {"command":"add","parent":"/body/p[1]","type":"run","props":{"revision.id":1,"revision.type":"ins","text":"A","revision.author":"Ada"}},
      {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"B","revision.author":"Ada"}}
    ]"#;
    let items = litchi_ops::batch::from_bytes(input, &Default::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&items, mode).unwrap();
        let after = commit.file();
        assert_eq!(after.text().unwrap().trim(), "originalAB");
        assert_eq!(value(after, "/revision[@id=2]", "text"), "B");
        assert_eq!(
            review(after, "accept").text().unwrap(),
            after.text().unwrap()
        );
        assert_eq!(
            review(after, "reject").text().unwrap(),
            file.text().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn invalid_and_conflicting_metadata_do_not_stage_partial_insertions() {
    let file = seed(SourceMode::Eager);
    for (key, v, code) in [
        ("revision.date", "yesterday", Code::InvalidValue),
        ("revision.id", "-1", Code::InvalidValue),
        ("revision.type", "bad", Code::InvalidValue),
        ("revision.type", "del", Code::UnsupportedProperty),
    ] {
        let bad = node("p", "not added").prop(Key::wire(key), v);
        let e = file.add("/body", bad).err().expect("bad revision");
        assert_eq!(e.code(), code);
        assert_eq!(e.property().unwrap().as_str(), key);
    }
    let tracked = node("run", "a").prop(Key::wire("revision.id"), 1);
    let once = file.add("/body/p[1]", tracked.clone()).unwrap().file;
    let e = once.add("/body/p[1]", tracked).err().expect("duplicate");
    assert_eq!(e.property().unwrap().as_str(), "revision.id");
    assert_eq!(once.text().unwrap().trim(), "originala");
}
