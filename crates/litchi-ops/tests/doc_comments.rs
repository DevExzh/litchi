//! DOC comments survive reopening the file, undo and replay.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, ItemResult, Props, batch, create, open_bytes};

fn apply(file: &File, json: &str) -> File {
    let ops = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let mut both = None;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file
            .batch(&ops, mode)
            .unwrap_or_else(|e| panic!("{mode:?} {e} at {:?} {json}", e.item()));
        for item in commit.value() {
            if let ItemResult::Failed(e) = item {
                panic!("{e}")
            }
        }
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
        let result = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        if let Some(first) = both.replace(result) {
            assert_eq!(comments(&first), comments(both.as_ref().unwrap()));
        }
    }
    both.unwrap()
}

fn comments(file: &File) -> Vec<(String, String, String, Option<String>)> {
    file.query("comment")
        .unwrap()
        .map(|node| {
            let node = node.unwrap();
            let view = node.view();
            let get = |key: &str| {
                view.format()
                    .unwrap()
                    .find(|p| p.key() == key)
                    .map(|p| p.to_string())
            };
            (
                view.text().unwrap().unwrap().into_owned(),
                get("author").unwrap(),
                get("initials").unwrap(),
                get("date"),
            )
        })
        .collect()
}

const ADD: &str = r#"[
{"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"May","initials":"M","date":"2024-05-11T14:07:00","text":"Hello\nworld","start":1,"end":3}},
{"command":"add","parent":"/body/p[1]/r[1]","type":"comment","props":{"author":"May","text":"Run"}},
{"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"Ada","text":"Across","endParagraph":2,"end":3}}
]"#;

#[test]
fn new_comments_and_byte_exact_noops() {
    let file = apply(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"A😀B"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Second"}}
    ]"#,
    );
    let edited = apply(&file, ADD);
    let all = comments(&edited);
    assert_eq!(all.len(), 3);
    assert_eq!(all[0].0, "Run");
    assert_eq!(
        all[1],
        (
            "Hello\nworld".into(),
            "May".into(),
            "M".into(),
            Some("2024-05-11T14:07:00".into())
        )
    );
    assert_eq!(all[2].0, "Across");
    let mut same = [
        ("author", "May"),
        ("initials", "M"),
        ("date", "2024-05-11T14:07:00"),
        ("text", "Hello\nworld"),
    ];
    for _ in 0..2 {
        let unchanged = edited
            .set("/comments/comment[2]", Props::from_wire(same))
            .unwrap();
        assert!(unchanged.to_bytes().unwrap() == edited.to_bytes().unwrap());
        same.reverse();
    }
    let back = apply(
        &edited,
        r#"[
        {"command":"set","path":"/comments/comment[2]","props":{"text":"X","initials":"A","author":"Ada","date":"2001-02-03T04:05:00"}},
        {"command":"set","path":"/comments/comment[2]","props":{"date":"2024-05-11T14:07:00","initials":"M","author":"May","text":"Hello\nworld"}}
    ]"#,
    );
    assert_eq!(comments(&back), all);
    let gone = apply(&back, r#"[{"command":"remove","path":"/comments"}]"#);
    assert!(comments(&gone).is_empty());
    assert_eq!(gone.text().unwrap(), file.text().unwrap());
}

#[test]
fn word_comments_share_owners_and_move_with_their_reference() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc").to_vec(),
    )
    .unwrap();
    let before = comments(&file);
    let more = apply(&file, ADD);
    assert_eq!(comments(&more)[3], before[0]);
    let fewer = apply(
        &more,
        r#"[
        {"command":"remove","path":"/comments/comment[2]"},
        {"command":"set","path":"/comments/comment[3]","props":{"author":"Jane","date":"2025-04-20T12:00:00","text":"New\nBody","initials":"J"}}
    ]"#,
    );
    let all = comments(&fewer);
    assert_eq!(all.len(), 3);
    assert_eq!(
        all[2],
        (
            "New\nBody".into(),
            "Jane".into(),
            "J".into(),
            Some("2025-04-20T12:00:00".into())
        )
    );
    for path in ["/footnote[1]", "/body/p[11]"] {
        let read = |f: &File| {
            f.get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                .into_owned()
        };
        assert_eq!(read(&file), read(&fewer));
    }
}

#[test]
fn errors_name_the_requested_field() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-review-controls.doc")
            .to_vec(),
    )
    .unwrap();
    for (key, value, code) in [
        ("Initials", "1234567890", Code::UnsupportedProperty),
        ("Date", "bad", Code::InvalidValue),
        ("date", "2025-01-01T09:01:02", Code::UnsupportedProperty),
    ] {
        let err = file
            .set(
                "/comments/comment[1]",
                Props::from_wire([("text", "OK"), (key, value)]),
            )
            .unwrap_err();
        assert_eq!((err.code(), err.property_wire()), (code, Some(key)));
    }
    let rest = apply(
        &file,
        r#"[{"command":"remove","path":"/comments/comment[1]"}]"#,
    );
    assert_eq!(comments(&rest), comments(&file)[1..]);
}

fn ranges(f: &File) -> Vec<(u32, Option<u32>, Option<u32>)> {
    let native = litchi_doc::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
    native
        .document()
        .comments()
        .unwrap()
        .iter()
        .map(|c| (c.reference_position, c.range_start, c.range_end))
        .collect()
}

#[test]
fn offsets_count_utf16_and_replay_counts_prior_references() {
    let file = apply(
        &create(FileFormat::Doc).unwrap(),
        r#"[
      {"command":"set","path":"/body/p[1]","props":{"text":"A😀B"}},
      {"command":"add","parent":"/body","type":"p","props":{"text":"Second"}},
      {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"May","text":"Part","start":1,"end":3}},
      {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"May","text":"Here","range":false}},
      {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"May","text":"Over\nTwo","endParagraph":2,"end":3}}
    ]"#,
    );
    assert_eq!(
        ranges(&file),
        [
            (3, Some(1), Some(3)),
            (5, None, None),
            (10, Some(0), Some(10))
        ]
    );
    for f in [
        file,
        open_bytes(
            include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc")
                .to_vec(),
        )
        .unwrap(),
    ] {
        let dump = f.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Doc)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(comments(replay.file()), comments(&f));
            assert_eq!(ranges(replay.file()), ranges(&f));
        }
    }
}

#[test]
fn a_detached_reference_replays_on_the_selected_text() {
    let mut writer = litchi_doc::Builder::new();
    writer.add_paragraph("abcdefgh").unwrap();
    writer.add_comment(
        litchi_doc::writer::CommentEntry::new(1, "remark", "Sue", "S").with_range(3, 6),
    );
    let file = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(ranges(&file), [(8, Some(3), Some(6))]);
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("detached"))
    );
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(ranges(replay.file()), [(6, Some(3), Some(6))]);
}

#[test]
fn run_boundaries_and_contradictory_keys() {
    let file = apply(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"First"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"Bold","bold":true}},
        {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"Sue","runStart":1,"runEnd":2}}
    ]"#,
    );
    assert_eq!(ranges(&file), [(9, Some(5), Some(9))]);
    for pair in [
        [("range", "false"), ("start", "0")],
        [("start", "0"), ("range", "false")],
        [("text", "a"), ("Text", "b")],
    ] {
        let mut node =
            litchi_ops::NewNode::wire("comment").prop(litchi_ops::Key::wire("author"), "Sue");
        for (k, v) in pair {
            node = node.prop(litchi_ops::Key::wire(k), v);
        }
        assert_eq!(
            file.add("/body/p[1]", node).unwrap_err().code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn replay_omits_deleted_reference_marks_without_losing_adjacent_comments() {
    let file = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/core/doc/data/bookmark-delete-redline.doc"
        )
        .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    let count = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("comment"))
        .count();
    // Two ranges cover only deleted characters. A third comment also
    // lost its reference. None has an anchor in the visible text.
    assert_eq!(count, 60);
    let warning = dump
        .warnings()
        .iter()
        .find(|w| w.message().contains("skipped 3 DOC comments"))
        .expect("count the selected comments");
    for index in [15, 16, 21] {
        assert!(
            warning
                .message()
                .contains(&format!("/comments/comment[{index}]"))
        );
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(comments(replay.file()).len(), count);
    }
}

fn annotated(n: u32) -> File {
    use litchi_doc::writer::{CommentEntry, ParagraphItem};
    let mut b = litchi_doc::Builder::new();
    for i in 0..n {
        let at = 6 * i;
        let mut entry = CommentEntry::new(
            at + 4,
            format!("Note {i}"),
            format!("Author {}", i % 3),
            "A",
        );
        if i % 3 != 0 {
            entry = entry.with_range(at, at + 4);
        }
        let mark = b.add_comment_with_mark(entry, Default::default());
        b.add_paragraph_items(
            vec![
                ParagraphItem::Text("Text".into(), Default::default()),
                ParagraphItem::Reference(mark),
            ],
            Default::default(),
        )
        .unwrap();
    }
    open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap()
}

#[test]
fn replay_publishes_ordered_comments_together() {
    for n in [16, 1000] {
        let file = annotated(n);
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("comment"))
                .count(),
            n as usize
        );
        let blank = create(FileFormat::Doc).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert!(
                replay.diagnostics().commits() < 10,
                "{mode:?} saved {} times",
                replay.diagnostics().commits()
            );
            assert_eq!(ranges(replay.file()), ranges(&file));
            assert_eq!(comments(replay.file()), comments(&file));
            assert!(
                replay
                    .patch()
                    .inverse()
                    .apply(replay.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == blank.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn comment_replay_falls_back_once_at_the_original_item() {
    let json=br#"[
        {"command":"meta","dumpVersion":2},
        {"command":"set","path":"/body/p[1]","props":{"text":"A"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"B"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"C"}},
        {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"Ann","text":"First"}},
        {"command":"add","parent":"/body/p[2]","type":"comment","props":{"author":"Ben","text":"Wrong","end":99}},
        {"command":"add","parent":"/body/p[3]","type":"comment","props":{"author":"Ann","text":"Last"}}
    ]"#;
    let ops = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let file = create(FileFormat::Doc).unwrap();
    let refused = file.batch(&ops, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (refused.item(), refused.code()),
        (Some(5), Code::InvalidValue)
    );
    let result = file.batch(&ops, BatchMode::BestEffort).unwrap();
    assert!(matches!(result.value()[5], ItemResult::Failed(_)));
    assert_eq!(
        ranges(result.file()),
        [(1, Some(0), Some(1)), (6, Some(5), Some(6))]
    );
}

#[test]
fn field_paragraph_warning_names_only_the_first_three_skipped_comments() {
    let mut file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc").to_vec(),
    )
    .unwrap();
    for _ in 0..4 {
        let new = litchi_ops::NewNode::wire("comment").prop(litchi_ops::Key::wire("author"), "May");
        file = file.add("/body/p[11]", new).unwrap().file;
    }
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("skipped 4 DOC comments"))
        .collect();
    assert_eq!(warnings.len(), 1);
    let message = warnings[0].message();
    assert!(
        message.ends_with("/comments/comment[2] /comments/comment[3] /comments/comment[4]"),
        "{message}"
    );
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(comments(replay.file()), comments(&file)[..1]);
}

#[test]
fn a_comment_cannot_split_a_field_or_a_reply_chain() {
    for (fixture, parent, props, obstacle, advice) in [
        (
            "word-text-structure",
            "/body/p[11]",
            r#""start":3,"end":8"#,
            "field",
            "whole paragraph",
        ),
        (
            "word-text-structure",
            "/body/p[11]/r[1]",
            r#""text":"Run""#,
            "field",
            "whole paragraph",
        ),
        (
            "word-text-structure",
            "/body/p[11]",
            r#""start":3"#,
            "field",
            "whole paragraph",
        ),
        (
            "word-review-controls",
            "/body/p[6]",
            r#""end":19"#,
            "reply",
            "before the first comment",
        ),
        (
            "word-review-controls",
            "/body/p[6]",
            r#""end":19,"text":"New""#,
            "reply",
            "before the first comment",
        ),
        (
            "word-review-controls",
            "/body/p[6]",
            r#""start":19"#,
            "reply",
            "whole paragraph",
        ),
    ] {
        let bytes = std::fs::read(format!(
            "../../test-data/microsoft-office/word/{fixture}.doc"
        ))
        .unwrap();
        let file = open_bytes(bytes.clone()).unwrap();
        let json = format!(
            r#"[{{"command":"add","parent":"{parent}","type":"comment","props":{{"author":"May",{props}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.property_wire(), None);
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(
            error.message().contains(obstacle) && error.message().contains(advice),
            "{error}"
        );
        let best = file.batch(&items, BatchMode::BestEffort).unwrap();
        assert!(matches!(&best.value()[0],ItemResult::Failed(e) if e.message()==error.message()));
        assert!(best.file().to_bytes().unwrap() == bytes);
    }
}
