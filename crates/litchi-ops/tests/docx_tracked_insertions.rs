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
        assert_eq!(after.query("revision").unwrap().count(), 1);
        assert_eq!(value(after, "/revision[@id=1]", "text"), "AB");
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
        let e = file.add("/body", bad).expect_err("bad revision");
        assert_eq!(e.code(), code);
        assert_eq!(e.property().unwrap().as_str(), key);
    }
    let tracked = node("run", "a").prop(Key::wire("revision.id"), 1);
    let once = file.add("/body/p[1]", tracked.clone()).unwrap().file;
    let e = once.add("/body/p[1]", tracked).expect_err("duplicate");
    assert_eq!(e.property().unwrap().as_str(), "revision.id");
    assert_eq!(once.text().unwrap().trim(), "originala");
}

#[test]
fn grouped_appends_match_individual_edits_and_report_the_conflicting_item() {
    use litchi_ops::{
        BatchItem, ItemResult,
        batch::{Options, Unsupported},
    };
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    item.props = Some(Props::from_wire([
        ("text", "same"),
        ("revision.author", "Ada"),
    ]));
    let mut duplicate = item.clone();
    duplicate
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("Revision.ID"), 1);
    for blank in [true, false] {
        let mut source = litchi_ops::create(FileFormat::Docx).unwrap();
        if !blank {
            source = source.add("/body", node("p", "seed")).unwrap().file;
        }
        let mut expected = source.clone();
        for _ in 0..3 {
            expected = expected.apply(&item).unwrap().file().clone();
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let actual = source.batch([&item, &item, &item], mode).unwrap();
            let file = actual.file();
            assert_eq!(file.to_bytes().unwrap(), expected.to_bytes().unwrap());
            assert_eq!(
                file.query("revision").unwrap().count(),
                if blank { 5 } else { 6 }
            );
            assert_eq!(
                review(file, "reject").text().unwrap().trim(),
                source.text().unwrap().trim()
            );
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let partial = source
                .batch_with([&item, &duplicate, &item], &options)
                .unwrap();
            let ItemResult::Applied(applied) = &partial.value()[1] else {
                panic!("valid properties were lost");
            };
            assert!(!applied.changed);
            assert_eq!(applied.warnings.len(), 2);
            assert_eq!(applied.warnings[0].property_wire(), Some("revision.author"));
            assert_eq!(applied.warnings[1].property_wire(), Some("Revision.ID"));
            assert!(applied.warnings.iter().all(|w| w.item() == Some(1)));
            let two = source.batch([&item, &item], mode).unwrap();
            assert_eq!(
                partial.file().to_bytes().unwrap(),
                two.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn empty_author_and_duplicate_keys() {
    let source = seed(SourceMode::Auto);
    let plain = node("p", "body");
    let ordinary = source.add("/body", plain.clone()).unwrap().file;
    let empty = source
        .add(
            "/body",
            plain.clone().prop(Key::wire("revision.author"), ""),
        )
        .unwrap()
        .file;
    assert_eq!(ordinary.to_bytes().unwrap(), empty.to_bytes().unwrap());
    for (a, b) in [
        ("revision.author", "Revision.Author"),
        ("Revision.Author", "revision.author"),
    ] {
        let duplicate = plain
            .clone()
            .prop(Key::wire(a), "Ada")
            .prop(Key::wire(b), "Bob");
        let error = source.add("/body", duplicate).expect_err("repeated author");
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(b));
    }
}

#[test]
fn tracking_mode_and_explicit_ids_keep_changes_distinct() {
    use std::io::{Cursor, Read};
    let source = seed(SourceMode::Auto)
        .set("/", Props::from_wire([("trackRevisions", "true")]))
        .unwrap();
    let run = |author| node("run", "after").prop(Key::wire("revision.author"), author);
    let mut edited = source.add("/body/p[1]", run("Ada")).unwrap().file;
    edited = edited
        .add("/body/p[1]", run("Ada").prop(Key::wire("revision.id"), 12))
        .unwrap()
        .file;
    edited = edited.add("/body/p[1]", run("Ben")).unwrap().file;
    let saved = edited.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(saved.clone()).unwrap();
    assert_eq!(reopened.query("revision").unwrap().count(), 3);
    assert_eq!(value(&reopened, "/revision[@id=12]", "author"), "Ada");
    assert_eq!(value(&reopened, "/revision[3]", "author"), "Ben");
    assert_eq!(
        review(&reopened, "reject").text().unwrap(),
        source.text().unwrap()
    );
    let mut before = zip::ZipArchive::new(Cursor::new(source.to_bytes().unwrap())).unwrap();
    let mut after = zip::ZipArchive::new(Cursor::new(saved)).unwrap();
    assert_eq!(before.len(), after.len());
    for i in 0..before.len() {
        let mut member = before.by_index(i).unwrap();
        let name = member.name().unwrap().into_owned();
        if name != "word/document.xml" {
            let (mut a, mut b) = (Vec::new(), Vec::new());
            member.read_to_end(&mut a).unwrap();
            after.by_name(&name).unwrap().read_to_end(&mut b).unwrap();
            assert_eq!(a, b, "{name}");
        }
    }
}
