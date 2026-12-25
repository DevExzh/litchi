//! Edits beside the marks that Word stores in binary documents: field
//! separators, field data, page number characters and section ends.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::refresh::{Options, Status};
use litchi_ops::{
    BatchMode, Code, File, Key, NewNode, Placement, Props, batch, create, open_bytes,
};

fn word(path: &str) -> File {
    let path = format!("{}/../../test-data/{path}", env!("CARGO_MANIFEST_DIR"));
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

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

fn with_text(value: &str) -> Props<'static> {
    Props::new().with(Key::wire("text"), value.to_owned())
}

fn reopened(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn unchanged(file: &File, next: &File) {
    assert!(next.to_bytes().unwrap() == file.to_bytes().unwrap());
}

#[test]
fn runs_that_are_marks_keep_them() {
    let mut own = create(FileFormat::Doc).unwrap();
    for (path, new) in [
        ("/", node("footer", &[("text", "Page "), ("field", "page")])),
        ("/body/p[1]", node("footnote", &[("text", "Note")])),
        ("/footnote[1]/p[1]", node("field", &[("fieldType", "page")])),
    ] {
        own = own.add(path, new).unwrap().file;
    }
    let cases = [
        (own.clone(), "/footer[1]/p[1]", 4),
        (own, "/footnote[1]/p[1]", 5),
        (word("ole/doc/3endnotes.doc"), "/header[1]/p[1]", 3),
        (
            word("microsoft-office/word/word-tables-layout.doc"),
            "/footer[2]/p[1]",
            3,
        ),
        // A page number character without a field.
        (word("govdocs1/doc/168065.doc"), "/footer[1]/p[2]", 2),
    ];
    for (file, paragraph, run) in cases {
        let path = format!("{paragraph}/r[{run}]");
        assert_eq!(text(&file, &path), "", "{path}");
        let same = file.set(&path, with_text("")).unwrap();
        unchanged(&file, &same);
        let error = file.set(&path, with_text("X")).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{path}");
        let error = file.remove(&path).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
    }
}

#[test]
fn tables_of_contents_from_word_are_rebuilt_and_removed() {
    let file = word("microsoft-office/word/word-math-navigation.doc");
    let heading = node(
        "paragraph",
        &[("text", "A new heading"), ("outlineLvl", "0")],
    );
    let file = file.add("/body", heading).unwrap().file;
    let done = file.refresh(&Options::new()).unwrap();
    let report = done.value();
    assert_eq!(report.count(Status::Refreshed), 1);
    let contents = text(done.file(), "/toc[1]");
    let lines: Vec<_> = contents.lines().collect();
    assert_eq!(
        lines[..2],
        [
            "TOC_SOURCE_H1_005 Equations\t1",
            "TOC_SOURCE_H2_005 Numbered cases\t1"
        ]
    );
    assert!(lines[2].starts_with("A new heading"), "{contents:?}");
    let again = reopened(done.file()).refresh(&Options::new()).unwrap();
    assert_eq!(again.value().refreshed(), 0);

    let count = file.query("equation").unwrap().count();
    let removed = reopened(&file.remove("/toc[1]").unwrap());
    assert_eq!(removed.query("toc").unwrap().count(), 0);
    assert_eq!(removed.query("equation").unwrap().count(), count);
}

#[test]
fn a_field_without_a_result_stays_when_it_has_none() {
    let file = word("govdocs1/doc/168065.doc");
    let done = file.refresh(&Options::new()).unwrap();
    assert_eq!(done.value().refreshed(), 0);
    unchanged(&file, done.file());

    // A result with a soft break is computed again like any other.
    let broken = file.set("/field[1]", with_text("a\nb")).unwrap();
    let done = reopened(&broken).refresh(&Options::new()).unwrap();
    assert_eq!(done.value().refreshed(), 1);
    assert_eq!(text(done.file(), "/field[1]"), "");
}

/// Text at the first position of a later section stays in that section.
#[test]
fn new_text_stays_in_its_section() {
    for (path, paragraph) in [
        ("govdocs1/doc/168065.doc", "/body/p[55]"),
        ("govdocs1/doc/798311.doc", "/body/p[55]"),
        ("ole/doc/watermark.doc", "/body/p[6]"),
    ] {
        let file = word(path);
        let sections = |file: &File| {
            file.query("section")
                .unwrap()
                .map(|n| n.unwrap().path().to_string())
                .collect::<Vec<_>>()
        };
        let before = text(&file, paragraph);
        for (new, shown) in [
            (node("run", &[("text", "Neu")]), "Neu"),
            (node("field", &[("fieldType", "page")]), ""),
            (node("footnote", &[("text", "Note")]), ""),
            (node("break", &[("type", "line")]), "\n"),
        ] {
            let next = reopened(&file.add(paragraph, new).unwrap().file);
            assert_eq!(sections(&next), sections(&file), "{path}");
            let after = text(&next, paragraph);
            assert!(after.contains(&before) && after.contains(shown), "{path}");
        }
        // One failed command must not take the others with it.
        let json = format!(
            r#"[{{"command":"add","parent":"{paragraph}","type":"break","props":{{"type":"line"}}}},
                {{"command":"set","path":"{paragraph}/r[99]","props":{{"text":"x"}}}}]"#
        );
        let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = file.batch(&commands, BatchMode::BestEffort).unwrap();
        assert!(text(result.file(), paragraph).contains('\n'), "{path}");
    }
}

#[test]
fn text_goes_after_the_mark_of_a_note() {
    let file = create(FileFormat::Doc).unwrap();
    let file = file
        .add("/body/p[1]", node("footnote", &[("text", "Note")]))
        .unwrap()
        .file;
    let first = |new: NewNode<'static>| new.at(Placement::Start);
    let next = file
        .add("/footnote[1]/p[1]", first(node("run", &[("text", "A ")])))
        .unwrap()
        .file;
    assert_eq!(text(&next, "/footnote[1]/p[1]/r[1]"), "");
    assert!(text(&next, "/footnote[1]").starts_with("A "));
    let error = file
        .add("/footnote[1]", first(node("paragraph", &[("text", "B")])))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
}

/// What `dump` writes for soft breaks in fields and for a run that switches
/// effects off beside a character style replays.
#[test]
fn dumps_of_edited_marks_replay() {
    let own = create(FileFormat::Doc).unwrap();
    let own = own
        .add(
            "/body/p[1]",
            node("field", &[("fieldType", "seq"), ("id", "F")]),
        )
        .unwrap()
        .file
        .add(
            "/body/p[1]",
            node("hyperlink", &[("url", "https://example.com/")]),
        )
        .unwrap()
        .file
        .set("/field[1]", with_text("line\nbreak"))
        .unwrap()
        .set("/field[2]", with_text("two\nlines"))
        .unwrap();
    let styled = word("ole/doc/watermark.doc")
        .set("/field[2]", with_text("Zz"))
        .unwrap();
    for (file, paragraph, edited) in [
        (own.clone(), "/body/p[1]", "line\nbreak"),
        (own, "/body/p[1]", "two\nlines"),
        (styled, "/body/p[2]", "Zz"),
    ] {
        let file = reopened(&file);
        let dump = file.dump().unwrap();
        let blank = create(FileFormat::Doc).unwrap();
        let next = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        assert!(text(next.file(), paragraph).contains(edited));
    }
}

/// A note whose font shares its name with another font of the file cannot
/// replay; the body still does.
#[test]
fn a_note_with_an_ambiguous_font_does_not_stop_the_dump() {
    let file = word("ole/doc/picture.doc");
    let file = file
        .add("/body/p[1]", node("endnote", &[("text", "Note")]))
        .unwrap()
        .file;
    let dump = file.dump().unwrap();
    assert!(!dump.items().is_empty());
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("headers and footers"))
    );
}
