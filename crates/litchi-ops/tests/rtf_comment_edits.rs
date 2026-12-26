//! Comment properties, anchors and exact inverse splices.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, batch, create, open_bytes};

fn edit(file: &File, commands: &str) -> File {
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file
        .batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{commands} {e}"));
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

#[test]
fn add_edit_dump_and_remove_comments() {
    let file = open_bytes(br"{\rtf1\ansi\pard One\par Two\par}".to_vec()).unwrap();
    let file = edit(
        &file,
        r#"[{"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"A{ב}😀","initials":"א\\","date":"2025-03-02T12:34:00Z","text":"{x} \\ 😀 שלום"}},{"command":"add","parent":"/body/p[2]","type":"comment","props":{"text":"Second"}}]"#,
    );
    let path = "/comments/comment[1]";
    assert_eq!(
        file.get(path).unwrap().view().text().unwrap().unwrap(),
        "{x} \\ 😀 שלום"
    );
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        replay
            .file()
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "{x} \\ 😀 שלום"
    );
    let changed = edit(
        &file,
        r#"[{"command":"set","path":"/comments/comment[1]","props":{"text":"Changed","author":"New","initials":"AB","date":"667322855"}}]"#,
    );
    let same = edit(
        &changed,
        r#"[{"command":"set","path":"/comments/comment[1]","props":{"date":"667322855","initials":"AB","author":"New","text":"Changed"}}]"#,
    );
    assert_eq!(changed.to_bytes().unwrap(), same.to_bytes().unwrap());
    let removed = edit(
        &changed,
        r#"[{"command":"remove","path":"/comments/comment[1]"}]"#,
    );
    assert_eq!(
        removed.get(path).unwrap().view().text().unwrap().unwrap(),
        "Second"
    );
}

#[test]
fn ranged_comment_preserves_unedited_controls() {
    let file=open_bytes(br"{\rtf1\ansi Before {\*\atrfstart 7}Marked{\*\atrfend 7}{\*\atnid AM}{\*\atnauthor Ada}\chatn{\*\annotation{\*\atnref 7}{\*\atnicn 2}Body} after\par}".to_vec()).unwrap();
    let edited = edit(
        &file,
        r#"[{"command":"set","path":"/comments/comment[1]","props":{"author":"Betty","date":"667322855"}}]"#,
    );
    let source = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(source.contains(r"{\*\atnicn 2}Body"));
    let removed = edit(
        &edited,
        r#"[{"command":"remove","path":"/comments/comment[1]"}]"#,
    );
    assert_eq!(
        removed.to_bytes().unwrap(),
        br"{\rtf1\ansi Before Marked after\par}"
    );
}

#[test]
fn multiline_comment_replays_in_place() {
    let file = open_bytes(
        br"{\rtf1\ansi a{\*\atnid BB}{\*\atnauthor Bob}\chatn{\*\annotation hi\par there}b\par}"
            .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    let result = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let node = result.file().get("/comments/comment[1]").unwrap();
    assert_eq!(node.view().text().unwrap().unwrap(), "hi\nthere");
}

#[test]
fn a_zero_source_date_survives_an_independent_author_edit() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/fdo38244.rtf"
    );
    let file = open_bytes(input.to_vec()).unwrap();
    for props in [
        r#""date":"0""#,
        r#""date":"0","author":"New""#,
        r#""author":"New","date":"0""#,
    ] {
        let command =
            format!(r#"[{{"command":"set","path":"/comments/comment[1]","props":{{{props}}}}}]"#);
        let result = edit(&file, &command);
        if props.contains("author") {
            let doc = litchi_rtf::Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
            assert_eq!(doc.annotations()[0].author, "New");
            assert_eq!(doc.annotations()[0].date.as_deref(), Some("0"));
        } else {
            assert_eq!(result.to_bytes().unwrap(), input);
        }
    }
}
