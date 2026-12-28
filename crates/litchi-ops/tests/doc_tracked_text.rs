//! Tracked DOC text has a displayed value and a separate stored CP range.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_doc::writer::TextRevision;
use litchi_doc::{Builder, CharacterFormatting, DateTime};
use litchi_ops::{BatchItem, BatchMode, File, Props, create, open_bytes};

fn source() -> Vec<u8> {
    let change = TextRevision::new("Ada").with_timestamp(DateTime {
        year: 2025,
        month: 3,
        day: 7,
        hour: 11,
        minute: 23,
        weekday: 5,
    });
    let deleted = CharacterFormatting {
        deletion_revision: Some(change.clone()),
        ..Default::default()
    };
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![
                ("A😀".into(), Default::default()),
                ("gone😀".into(), deleted.clone()),
                ("right".into(), Default::default()),
                (
                    "new".into(),
                    CharacterFormatting {
                        insertion_revision: Some(change),
                        ..Default::default()
                    },
                ),
            ],
            Default::default(),
        )
        .unwrap();
    let table = writer.add_table(1, 1).unwrap();
    writer
        .set_table_cell_paragraph_runs(
            table,
            0,
            0,
            vec![
                ("gone".into(), deleted),
                ("kept".into(), Default::default()),
            ],
            Default::default(),
        )
        .unwrap();
    writer.build().unwrap().to_bytes().unwrap()
}

fn word_review() -> File {
    litchi_ops::open(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/word/word-review-controls.doc"),
    )
    .unwrap()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

fn set(path: &str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(props);
    item
}

#[test]
fn revisions_remain_addressable_but_deletions_are_not_ordinary_text() {
    let file = open_bytes(source()).unwrap();
    assert_eq!(text(&file, "/body/p[1]"), "A😀rightnew");
    assert_eq!(text(&file, "/body/p[1]/r[2]"), "right");
    assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[1]"), "kept");
    assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "kept");
    assert!(!file.text().unwrap().contains("gone"));
    assert!(
        file.view(litchi_ops::view::Mode::Text)
            .unwrap()
            .contains("A😀rightnew")
    );
    assert_eq!(
        file.query("revision[@type=del][@author=Ada]")
            .unwrap()
            .count(),
        2
    );
    assert_eq!(text(&file, "/revision[1]"), "gone😀");
    assert_eq!(text(&file, "/revision[2]"), "new\n");
    let revision = file.get("/revision[1]").unwrap();
    for (key, value) in [
        ("type", "del"),
        ("author", "Ada"),
        ("date", "2025-03-07T11:23:00"),
        ("text", "gone😀"),
    ] {
        let property = revision
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .unwrap();
        assert_eq!(property.to_string(), value);
    }
    #[cfg(feature = "markdown")]
    {
        use litchi_markdown::ToMarkdown;
        let md = file.to_markdown().unwrap();
        assert!(md.contains("A😀rightnew") && !md.contains("gone"), "{md}");
    }
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("tracked"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(text(replay.file(), "/body/p[1]"), "A😀rightnew");
        assert_eq!(text(replay.file(), "/body/tbl[1]/tr[1]/tc[1]"), "kept");
    }
}

#[test]
fn edits_beside_a_deletion_keep_the_original_mark() {
    let bytes = source();
    let file = open_bytes(bytes.clone()).unwrap();
    let p = "/body/p[1]";
    let assign = |value| set(p, Props::from_wire([("text", value)]));
    assert_eq!(
        file.apply(assign("A😀rightnew"))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        bytes
    );
    for value in ["B😀rightnew", "A😀longernew", "A😀+rightnew", "togethernew"] {
        let changed = file.apply(assign(value)).unwrap();
        assert_eq!(text(changed.file(), p), value);
        assert_eq!(text(changed.file(), "/revision[1]"), "gone😀");
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = file
            .batch(&[assign("A😀longernew"), assign("A😀rightnew")], mode)
            .unwrap();
        assert_eq!(text(changed.file(), p), "A😀rightnew");
        assert_eq!(text(changed.file(), "/revision[1]"), "gone😀");
        let result = file
            .batch(
                &[
                    set(
                        "/",
                        Props::from_wire([("find", "right"), ("replace", "longer")]),
                    ),
                    set("/body/p[1]/r[1]", Props::from_wire([("text", "B")])),
                ],
                mode,
            )
            .unwrap();
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let saved = open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(text(&saved, p), "Blongernew");
        assert_eq!(text(&saved, "/revision[1]"), "gone😀");
        let restored = saved
            .set("/revision[1]", Props::from_wire([("action", "reject")]))
            .unwrap();
        assert_eq!(text(&restored, p), "Bgone😀longernew");
    }
}

#[test]
fn a_shared_save_id_does_not_make_a_replacement_a_move() {
    let file = word_review();
    assert_eq!(file.query("revision[@type=del]").unwrap().count(), 1);
    assert_eq!(text(&file, "/revision[3]"), "REVIEW_DELETE_003");
    assert!(!file.text().unwrap().contains("REVIEW_DELETE_003"));
}

#[test]
#[cfg(feature = "conversion")]
fn docx_keeps_the_text_and_its_owner() {
    let file = open_bytes(source()).unwrap();
    let converted = open_bytes(file.convert_to(FileFormat::Docx).unwrap().output).unwrap();
    assert_eq!(text(&converted, "/revision[1]"), "gone😀");
    assert_eq!(
        converted
            .query("revision[@type=del][@author=Ada]")
            .unwrap()
            .count(),
        2
    );
    let first = converted.get("/revision[1]").unwrap();
    assert!(
        first
            .view()
            .format()
            .unwrap()
            .any(|p| p.key() == "date" && p.to_string() == "2025-03-07T11:23:00Z")
    );
}

#[test]
fn bookmark_uses_the_visible_occurrence_after_a_deletion() {
    use litchi_ops::{Key, NewNode};

    let file = open_bytes(source())
        .unwrap()
        .set("/body/p[1]/r[2]", Props::from_wire([("text", "gone😀")]))
        .unwrap();
    let marked = file
        .add(
            "/body/p[1]",
            NewNode::wire("bookmark")
                .prop(Key::wire("name"), "Shown")
                .prop(Key::wire("text"), "gone😀"),
        )
        .unwrap();
    let package = litchi_doc::Package::from_bytes(&marked.file.to_bytes().unwrap()).unwrap();
    let mark = &package.document().bookmarks().unwrap()[0];
    assert_eq!((mark.start, mark.end), (9, 15));
}

#[test]
fn warning_keeps_the_other_property_in_either_order() {
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let file = word_review();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for properties in [
            [("TeXt", "overwrite"), ("markRPr.bold", "true")],
            [("markRPr.bold", "true"), ("TeXt", "overwrite")],
        ] {
            let item = set("/body/p[4]", Props::from_wire(properties));
            let result = file.batch_with(&[item], &options).unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("expected a warning")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some("TeXt"));
            let p = result.file().get("/body/p[4]").unwrap();
            assert!(
                p.view()
                    .format()
                    .unwrap()
                    .any(|v| v.key() == "markRPr.bold" && v.to_string() == "true")
            );
        }
    }
}

#[path = "doc_tracked_text/stories.rs"]
mod stories;
