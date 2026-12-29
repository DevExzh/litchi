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
