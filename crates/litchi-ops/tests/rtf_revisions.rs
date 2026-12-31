#![cfg(feature = "rtf")]

use litchi_ops::{
    BatchItem, BatchMode, Code, File, Props,
    batch::{Options, Unsupported},
    open_bytes,
};

const REVIEW: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-review-controls.rtf");
const MOVES: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tracked-moves.rtf");
const STORIES: &[u8] = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\ftnbj{\header Header {\revised\revauth1\revdttm667323072 HeadNew}\par}{\footer Footer {\deleted\revauthdel1\revdttmdel667323072 FootOld}\par}\pard Before {\revised\revauth1\revdttm667323072 New}{\deleted\revauthdel1\revdttmdel667323072 Old} after{\super\chftn}{\footnote \chftn Note {\revised\revauth1\revdttm667323072 NoteNew}\par}\par\trowd\cellx3000\pard\intbl Cell {\deleted\revauthdel1\revdttmdel667323072 CellOld}\cell\row\pard End\par}";

fn prop(file: &File, path: &str, key: &str) -> String {
    if key == "text" {
        return file
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
    }
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn item(path: &'static str, action: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([("action", action)]));
    item
}

#[test]
fn word_revisions_in_source_order() {
    let file = open_bytes(REVIEW).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 3);
    assert_eq!(prop(&file, "/revision[1]", "type"), "format");
    assert_eq!(prop(&file, "/revision[2]", "type"), "ins");
    assert_eq!(prop(&file, "/revision[3]", "type"), "del");
    assert_eq!(
        prop(&file, "/revision[@type=del]", "text"),
        "REVIEW_DELETE_003"
    );
    assert_eq!(prop(&file, "/revision[2]", "author"), "Ryker Zhu");
    assert_eq!(prop(&file, "/revision[1]", "date"), "2026-10-15T13:49:00");
    assert_eq!(file.to_bytes().unwrap(), REVIEW);

    let file = open_bytes(STORIES).unwrap();
    assert_eq!(file.query("revision[@type=del]").unwrap().count(), 3);
    let mut nodes = file.query("revision[@author=Ada]").unwrap();
    for (i, expected) in ["HeadNew", "FootOld", "New", "Old", "NoteNew", "CellOld"]
        .into_iter()
        .enumerate()
    {
        let node = nodes.next().unwrap().unwrap();
        assert_eq!(node.path().to_string(), format!("/revision[{}]", i + 1));
        assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
    }
    assert!(nodes.next().is_none());
}

#[test]
fn single_changes_keep_unknown_bytes_and_unicode() {
    let src=br"{\rtf1\ansi A{\*\vendor abc}{\deleted\revauth0 old}{\b\revised\revauth0 \u945?{\i !}}Z\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    assert_eq!(prop(&file, "/revision[2]", "text"), "α!");
    let result = file
        .set(
            "/revision[2]",
            Props::from_wire([("revision.action", "accept")]),
        )
        .unwrap();
    assert_eq!(
        result.to_bytes().unwrap(),
        br"{\rtf1\ansi A{\*\vendor abc}{\deleted\revauth0 old}{\b\u945?{\i !}}Z\par}"
    );
    assert_eq!(result.query("revision").unwrap().count(), 1);
}

#[test]
fn bulk_review_and_undo() {
    for source in [REVIEW, STORIES, MOVES] {
        for action in ["accept", "reject"] {
            let file = open_bytes(source).unwrap();
            let path = if source == MOVES {
                "/revision[2]"
            } else {
                "/revision"
            };
            let edited = file.apply(item(path, action)).unwrap();
            let bytes = edited.file().to_bytes().unwrap();
            let reopened = open_bytes(bytes.clone()).unwrap();
            assert_eq!(reopened.query("revision").unwrap().count(), 0);
            let text = reopened.text().unwrap();
            if source == REVIEW {
                assert_eq!(text.contains("REVIEW_INSERT_003"), action == "accept");
                assert_eq!(text.contains("REVIEW_DELETE_003"), action == "reject");
            } else if source == MOVES {
                assert_eq!(text.matches("SOURCE_018").count(), 1);
                assert_eq!(
                    text.find("SOURCE_018").unwrap() < text.find("ANCHOR_018").unwrap(),
                    action == "reject"
                );
            } else {
                let raw = std::str::from_utf8(&bytes).unwrap();
                for word in ["HeadNew", "NoteNew", "New"] {
                    assert_eq!(raw.contains(word), action == "accept");
                }
                for word in ["CellOld", "FootOld", "Old"] {
                    assert_eq!(raw.contains(word), action == "reject");
                }
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([item(path, action)], mode).unwrap();
                assert_eq!(commit.file().to_bytes().unwrap(), bytes);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
            }
        }
    }
}

#[test]
fn filters_warnings_and_duplicates() {
    let file = open_bytes(STORIES).unwrap();
    let path = "/revision[@author=ada][@type=del]";
    let options = Options::new().unsupported(Unsupported::Warn);
    for mut kv in [
        [("action", "accept"), ("AUTHOR", "Bob")],
        [("AUTHOR", "Bob"), ("action", "accept")],
    ] {
        let mut cmd = item(path, "accept");
        cmd.props = Some(Props::from_wire(kv));
        let result = file.apply_with(&cmd, &options).unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some("AUTHOR"));
        assert_eq!(result.file().query("revision").unwrap().count(), 3);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file
                .batch_with([cmd.clone()], &options.clone().mode(mode))
                .unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                result.file().to_bytes().unwrap()
            );
        }
        for pair in &mut kv {
            if pair.0 == "AUTHOR" {
                *pair = ("revision.action", "reject")
            }
        }
        assert_eq!(
            file.set(path, Props::from_wire(kv)).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    assert_eq!(
        file.apply_with(item(path, "garbage"), &options)
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn staged_paths_use_the_surviving_revisions() {
    let src=br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised\revauth1 one}{\deleted\revauthdel1 two}B\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file
            .batch(
                [
                    item("/revision[1]", "reject"),
                    item("/revision[1]", "reject"),
                ],
                mode,
            )
            .unwrap();
        assert_eq!(commit.file().text().unwrap().trim(), "AtwoB");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            src
        );
    }
    let error = file
        .batch(
            [
                item("/revision[1]", "reject"),
                item("/revision[2]", "accept"),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), src);
}

#[test]
fn dump_warns_and_replays_visible_text() {
    let file=open_bytes(br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised\revauth1 one}{\deleted\revauthdel1 two}B\par}".as_slice()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("revision"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = litchi_ops::create(litchi_core::FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(copy.file().text().unwrap().contains("AoneB"));
    }
}

#[test]
fn permissions_keep_source_order_and_only_explicit_ids() {
    let bytes = br"{\rtf1 a\ebcstart b{\*\protstart 0300010003000000}c\ebcend d{\*\protend 0300010003000000}e}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    assert_eq!(file.query("permStart").unwrap().count(), 2);
    assert_eq!(prop(&file, "/permStart[1]", "text"), "bc");
    assert_eq!(prop(&file, "/permStart[2]", "id"), "0300010003000000");
    assert_eq!(
        prop(&file, "/permStart[@id=0300010003000000]", "text"),
        "cd"
    );
    assert!(
        file.set("/permStart[1]", Props::from_wire([("id", "01")]))
            .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}
