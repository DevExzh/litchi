//! DOC surface through the unified API: run, table,
//! header/footer, note and comment reads; run and paragraph formatting;
//! paragraph add/remove/move/swap; exact no-ops, signature and encryption
//! policies, and read-back after reopen.
#![cfg(feature = "doc")]

use std::io::Cursor;

use litchi_doc::writer::{CharacterFormatting, CommentEntry, FootnoteEntry, ParagraphFormatting};
use litchi_ops::{Code, File, NewNode, Placement, open_bytes, props};

/// Paragraph 1 is plain, paragraph 2 has three runs ("plain ", bold "bold",
/// italic " tail"), then "after" and "last". The builder places the 2x2
/// table after the paragraphs and closes the story with an empty paragraph.
fn rich_doc() -> Vec<u8> {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("first").unwrap();
    builder
        .add_paragraph_runs(
            vec![
                (
                    "plain ".to_string(),
                    CharacterFormatting {
                        font_name: Some("Arial".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
                (
                    "bold".to_string(),
                    CharacterFormatting {
                        bold: Some(true),
                        font_name: Some("Courier New".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
                (
                    " tail".to_string(),
                    CharacterFormatting {
                        italic: Some(true),
                        font_name: Some("Arial".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    let table = builder.add_table(2, 2).unwrap();
    for (row, column, text) in [(0, 0, "a1"), (0, 1, "b1"), (1, 0, "a2"), (1, 1, "b2")] {
        builder
            .set_table_cell_text(table, row, column, text)
            .unwrap();
    }
    builder.add_paragraph("after").unwrap();
    builder.add_paragraph("last").unwrap();
    let mut output = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

/// Two body paragraphs, the second anchoring a comment and a footnote, and
/// an odd header.
fn story_doc() -> Vec<u8> {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("Body").unwrap();
    builder.add_paragraph("noted").unwrap();
    builder.set_odd_header("Header text");
    builder.add_footnote(FootnoteEntry::new(7, "Footnote text", 1));
    builder.add_comment(CommentEntry::new(6, "A remark", "Reviewer", "RV"));
    let mut output = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"));
    let view = node.view();
    view.format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn body_texts(file: &File) -> Vec<String> {
    file.query("/body > p")
        .unwrap()
        .map(|node| {
            node.unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap_or_default()
                .into_owned()
        })
        .collect()
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

#[test]
fn reads_reach_runs_tables_headers_notes_and_comments() {
    let file = open_bytes(rich_doc()).unwrap();
    assert_eq!(text(&file, "/body/p[2]"), "plain bold tail");
    assert_eq!(text(&file, "/body/p[2]/r[2]"), "bold");
    assert_eq!(
        prop(&file, "/body/p[2]/r[2]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&file, "/body/p[2]/r[2]", "font").as_deref(),
        Some("Courier New")
    );
    assert_eq!(
        prop(&file, "/body/p[2]/r[3]", "italic").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&file, "/body/p[2]/r[1]", "bold"), None);
    assert_eq!(prop(&file, "/body/p[1]", "align").as_deref(), Some("left"));

    assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[2]"), "b1");
    assert_eq!(text(&file, "/body/tbl[1]/tr[2]/tc[1]/p[1]"), "a2");
    assert_eq!(prop(&file, "/body/tbl[1]", "rows").as_deref(), Some("2"));
    assert_eq!(prop(&file, "/body/tbl[1]", "cols").as_deref(), Some("2"));

    let stories = open_bytes(story_doc()).unwrap();
    assert_eq!(text(&stories, "/header[1]"), "Header text");
    assert_eq!(
        prop(&stories, "/header[1]", "type").as_deref(),
        Some("default")
    );
    assert_eq!(text(&stories, "/header[@type=default]"), "Header text");
    assert!(text(&stories, "/footnote[1]").contains("Footnote text"));
    assert!(text(&stories, "/comments/comment[1]").contains("A remark"));
    assert_eq!(
        prop(&stories, "/comments/comment[1]", "author").as_deref(),
        Some("Reviewer")
    );

    // The body lists paragraphs and the table in document order.
    let body = file.get("/body").unwrap();
    let kinds = body
        .view()
        .children()
        .map(|child| child.unwrap().view().kind())
        .collect::<Vec<_>>();
    assert_eq!(kinds, {
        use litchi_ops::ElementKind::{Paragraph, Table};
        [Paragraph, Paragraph, Paragraph, Paragraph, Table, Paragraph]
    });
    // `/body/p[N]` counts paragraphs outside tables.
    assert_eq!(text(&file, "/body/p[3]"), "after");

    let bold_runs = file
        .query("r[bold=true]")
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect::<Vec<_>>();
    assert_eq!(bold_runs, ["/body/p[2]/r[2]"]);
    assert_eq!(file.query("tc").unwrap().count(), 4);
    // A retained paragraph match still owns its cell after the walk finishes.
    let cells = file
        .query("tc > p[align=left]")
        .unwrap()
        .collect::<litchi_ops::Result<Vec<_>>>()
        .unwrap();
    assert_eq!(cells.len(), 4);
    for node in cells {
        let path = node.positional_path().to_string();
        assert_eq!(node.view().text().unwrap().unwrap(), text(&file, &path));
        assert_eq!(node.view().children().count(), 1);
    }
    assert_eq!(
        file.get("/body/tbl[2]").unwrap_err().code(),
        Code::PathNotFound
    );
    // Hyperlinks are projected: this paragraph has none.
    assert_eq!(
        file.get("/body/p[2]/hyperlink[1]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(
        file.get("/body/p[2]/picture[1]").unwrap_err().code(),
        Code::PathNotFound
    );
}

#[test]
fn run_and_paragraph_formatting_round_trip() {
    let file = open_bytes(rich_doc()).unwrap();
    let edited = file
        .set(
            "/body/p[2]/r[2]",
            props! {
                litchi_ops::Key::wire("text") => "BOLDER",
                litchi_ops::Key::wire("italic") => true,
                litchi_ops::Key::wire("underline") => "single",
                litchi_ops::Key::wire("size") => "18pt",
                litchi_ops::Key::wire("color") => "FF0000",
                litchi_ops::Key::wire("font") => "Arial",
            },
        )
        .unwrap();
    for file in [edited.clone(), reopen(&edited)] {
        assert_eq!(text(&file, "/body/p[2]"), "plain BOLDER tail");
        let run = "/body/p[2]/r[2]";
        assert_eq!(text(&file, run), "BOLDER");
        assert_eq!(prop(&file, run, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&file, run, "italic").as_deref(), Some("true"));
        assert_eq!(prop(&file, run, "underline").as_deref(), Some("single"));
        assert_eq!(prop(&file, run, "size").as_deref(), Some("18pt"));
        assert_eq!(prop(&file, run, "font").as_deref(), Some("Arial"));
        assert_eq!(prop(&file, run, "color").as_deref(), Some("#FF0000"));
        // Neighbours are untouched.
        assert_eq!(prop(&file, "/body/p[2]/r[3]", "size"), None);
        assert_eq!(text(&file, "/body/p[2]/r[3]"), " tail");
    }
    // The source handle is unchanged.
    assert_eq!(text(&file, "/body/p[2]/r[2]"), "bold");

    let whole = file
        .set("/body/p[1]", props! { litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("size") => "14pt" })
        .unwrap();
    let whole = reopen(&whole);
    assert_eq!(
        prop(&whole, "/body/p[1]/r[1]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&whole, "/body/p[1]/r[1]", "size").as_deref(),
        Some("14pt")
    );

    // A scoped query formats every match in one native commit.
    let all = file
        .set(
            "/body/p[2] > r",
            props! { litchi_ops::Key::wire("color") => "0000FF" },
        )
        .unwrap();
    let all = reopen(&all);
    for run in 1..=3 {
        assert_eq!(
            prop(&all, &format!("/body/p[2]/r[{run}]"), "color").as_deref(),
            Some("#0000FF")
        );
    }
}

#[test]
fn unchanged_assignments_are_exact_noops() {
    let file = open_bytes(rich_doc()).unwrap();
    let source = file.to_bytes().unwrap();
    let cases: [(&str, litchi_ops::Props<'_>); 5] = [
        (
            "/body/p[2]/r[2]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("bold") => true }).unwrap(),
        ),
        (
            "/body/p[2]/r[2]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("text") => "bold", litchi_ops::Key::wire("font") => "Courier New" })
                .unwrap(),
        ),
        (
            "/body/p[2]/r[1]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("italic") => false, litchi_ops::Key::wire("underline") => "none" })
                .unwrap(),
        ),
        (
            "/body/p[1]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("text") => "first", litchi_ops::Key::wire("bold") => false }).unwrap(),
        ),
        (
            "/body/p[2]/r[1]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("color") => "auto" }).unwrap(),
        ),
    ];
    for (path, props) in cases {
        let edited = file.set(path, props).unwrap();
        assert_eq!(edited.to_bytes().unwrap(), source, "{path}");
    }
    let moved = file.move_to(
        "/body/p[2]",
        Placement::Position(litchi_core::Position::new(1)),
    );
    assert_eq!(moved.unwrap().to_bytes().unwrap(), source);
    let swapped = file.swap("/body/p[3]", "/body/p[3]").unwrap();
    assert_eq!(swapped.to_bytes().unwrap(), source);
}

#[test]
fn paragraphs_add_remove_move_and_swap() {
    let file = open_bytes(rich_doc()).unwrap();
    assert_eq!(
        body_texts(&file),
        ["first", "plain bold tail", "after", "last", ""]
    );

    let added = file
        .add(
            "/body",
            NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "appended"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[6]");
    assert_eq!(
        body_texts(&reopen(&added.file)),
        ["first", "plain bold tail", "after", "last", "", "appended"]
    );
    let front = file
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(litchi_ops::Key::wire("text"), "front")
                .at(Placement::Start),
        )
        .unwrap();
    assert_eq!(
        body_texts(&reopen(&front.file)),
        ["front", "first", "plain bold tail", "after", "last", ""]
    );

    let removed = file.remove("/body/p[1]").unwrap();
    assert_eq!(
        body_texts(&reopen(&removed)),
        ["plain bold tail", "after", "last", ""]
    );
    let run_removed = file.remove("/body/p[2]/r[2]").unwrap();
    assert_eq!(text(&reopen(&run_removed), "/body/p[2]"), "plain  tail");

    let moved = file.move_to("/body/p[2]", Placement::End).unwrap();
    let moved = reopen(&moved);
    assert_eq!(
        body_texts(&moved),
        ["first", "after", "last", "", "plain bold tail"]
    );
    assert_eq!(
        prop(&moved, "/body/p[5]/r[2]", "bold").as_deref(),
        Some("true")
    );
    // The table stays where it was.
    assert_eq!(text(&moved, "/body/tbl[1]/tr[1]/tc[1]"), "a1");

    let swapped = file.swap("/body/p[1]", "/body/p[4]").unwrap();
    assert_eq!(
        body_texts(&reopen(&swapped)),
        ["last", "plain bold tail", "after", "first", ""]
    );

    // The source handle never changes.
    assert_eq!(
        body_texts(&file),
        ["first", "plain bold tail", "after", "last", ""]
    );
}

#[test]
fn refusals_are_typed() {
    let file = open_bytes(rich_doc()).unwrap();
    let cases = [
        file.set(
            "/body/p[2]/r[2]",
            props! { litchi_ops::Key::wire("underline") => "wave" },
        )
        .unwrap_err(),
        file.set(
            "/body/p[2]/r[2]",
            props! { litchi_ops::Key::wire("font") => "No Such Font" },
        )
        .unwrap_err(),
        file.set(
            "/body/tbl[1]/tr[1]/tc[1]/p[1]",
            props! { litchi_ops::Key::wire("text") => "x" },
        )
        .unwrap_err(),
        open_bytes(story_doc())
            .unwrap()
            .set(
                "/header[1]/p[1]",
                props! { litchi_ops::Key::wire("bold") => true },
            )
            .unwrap_err(),
        file.set(
            "/body/p[2]/r[2]",
            props! { litchi_ops::Key::wire("textOutline") => "single" },
        )
        .unwrap_err(),
        file.add(
            "/body/p[1]",
            NewNode::wire("r").prop(litchi_ops::Key::wire("text"), ""),
        )
        .unwrap_err(),
    ];
    let codes = cases
        .iter()
        .map(litchi_ops::Error::code)
        .collect::<Vec<_>>();
    assert_eq!(
        codes,
        [
            Code::UnsupportedCapability,
            Code::NotFound,
            Code::UnsupportedCapability,
            Code::UnsupportedCapability,
            Code::UnsupportedCapability,
            Code::InvalidValue,
        ]
    );
    assert_eq!(
        file.set(
            "/body/p[2]/r[2]",
            props! { litchi_ops::Key::wire("size") => "0.25pt" }
        )
        .unwrap_err()
        .code(),
        Code::InvalidValue
    );
    let single = open_bytes({
        let mut builder = litchi_doc::Builder::new();
        builder.add_paragraph("only").unwrap();
        let mut output = Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut output).unwrap();
        output.into_inner()
    })
    .unwrap();
    assert_eq!(
        single.remove("/body/p[1]").unwrap_err().code(),
        Code::InvalidArgument
    );
}

#[test]
fn signed_documents_refuse_every_write() {
    let plain = rich_doc();
    let signed = open_bytes(signed_compound(plain)).unwrap();
    assert!(matches!(signed, File::Signed(_)));
    let errors = [
        signed
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("outline") => true},
            )
            .unwrap_err(),
        signed
            .set(
                "/body/p[2]/r[2]",
                props! { litchi_ops::Key::wire("bold") => false },
            )
            .unwrap_err(),
        signed
            .add(
                "/body",
                NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "x"),
            )
            .unwrap_err(),
        signed.remove("/body/p[1]").unwrap_err(),
        signed.move_to("/body/p[1]", Placement::End).unwrap_err(),
        signed.swap("/body/p[1]", "/body/p[2]").unwrap_err(),
    ];
    for error in errors {
        assert_eq!(error.code(), Code::DocumentProtected);
    }
    let File::Signed(wrapper) = signed else {
        unreachable!()
    };
    let unsigned = wrapper.unsign();
    let edited = unsigned.remove("/body/p[1]").unwrap();
    assert_eq!(body_texts(&reopen(&edited)).len(), 4);
}

#[cfg(feature = "encryption")]
#[test]
fn encrypted_documents_refuse_writes_without_downgrade() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("secret body").unwrap();
    builder.add_paragraph("second").unwrap();
    builder
        .set_password("pw", litchi_doc::writer::EncryptionProfile::OfficeBinaryRc4)
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut output).unwrap();
    let File::Locked(locked) = open_bytes(output.into_inner()).unwrap() else {
        panic!("an encrypted DOC opens locked")
    };
    let file = locked
        .unlock(litchi_ops::Password::new("pw".to_owned()))
        .unwrap();
    assert_eq!(text(&file, "/body/p[1]"), "secret body");
    let errors = [
        file.set(
            "/body/p[1]/r[1]",
            props! {litchi_ops::Key::wire("outline") => true},
        )
        .unwrap_err(),
        file.set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("bold") => true },
        )
        .unwrap_err(),
        file.set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "x" },
        )
        .unwrap_err(),
        file.add("/body", NewNode::wire("p")).unwrap_err(),
        file.remove("/body/p[2]").unwrap_err(),
        file.move_to("/body/p[1]", Placement::End).unwrap_err(),
    ];
    for error in errors {
        assert_eq!(error.code(), Code::DocumentProtected, "{}", error.message());
    }
}

fn signed_compound(bytes: Vec<u8>) -> Vec<u8> {
    use litchi_cfb::{OleFile, OleWriter};

    let mut source = OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
        .expect("open DOC source");
    let mut writer = OleWriter::new();
    for path in source.list_streams() {
        let path = path.iter().map(String::as_str).collect::<Vec<_>>();
        for depth in 1..path.len() {
            writer.create_storage(&path[..depth]).unwrap();
        }
        let data = source.open_stream(&path).unwrap();
        writer.create_stream(&path, &data).unwrap();
    }
    writer
        .create_stream(&["_signatures"], b"test signature")
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn transactions_and_batches_stage_structure_and_format_atomically() {
    let file = open_bytes(rich_doc()).unwrap();
    let edited = file
        .edit(|tx| {
            tx.set(
                "/body/p[2]/r[1]",
                props! { litchi_ops::Key::wire("bold") => true },
            )?;
            tx.add(
                "/body",
                NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "added"),
            )?;
            tx.remove("/body/p[1]")?;
            tx.swap("/body/p[1]", "/body/p[2]")?;
            Ok(())
        })
        .unwrap();
    let edited = reopen(edited.file());
    assert_eq!(
        body_texts(&edited),
        ["after", "plain bold tail", "last", "", "added"]
    );
    assert_eq!(
        prop(&edited, "/body/p[2]/r[1]", "bold").as_deref(),
        Some("true")
    );

    // A failing step rolls the whole transaction back.
    let error = file
        .edit(|tx| {
            tx.remove("/body/p[1]")?;
            tx.set(
                "/body/p[9]",
                props! { litchi_ops::Key::wire("bold") => true },
            )?;
            Ok(())
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::PathNotFound);
    assert_eq!(
        body_texts(&file),
        ["first", "plain bold tail", "after", "last", ""]
    );
}

/// Over the DOC corpus: every story node reads, and the runs of every plain
/// body paragraph spell exactly its text, so run targets and paragraph
/// targets address the same characters.
#[test]
fn corpus_reads_agree_between_paragraphs_and_runs() {
    let directory =
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/doc");
    let mut names = std::fs::read_dir(&directory)
        .unwrap()
        .map(|entry| entry.unwrap().file_name().into_string().unwrap())
        .filter(|name| name.ends_with(".doc"))
        .collect::<Vec<_>>();
    names.sort();
    let (mut files, mut paragraphs) = (0usize, 0usize);
    for name in names {
        let Ok(file @ File::Doc(_)) = open_bytes(std::fs::read(directory.join(&name)).unwrap())
        else {
            continue;
        };
        let Ok(root) = file.get("/") else { continue };
        files += 1;
        // Every top-level child reads or fails with a typed error.
        for child in root.view().children() {
            let Ok(child) = child else { continue };
            let _ = child.view().text();
            let _ = child.view().format().map(Iterator::count);
        }
        let Ok(body) = file.query("/body > p") else {
            continue;
        };
        for (index, node) in body.take(40).enumerate() {
            let Ok(node) = node else { break };
            let Ok(Some(text)) = node.view().text() else {
                continue;
            };
            if text.chars().any(char::is_control) {
                continue;
            }
            let path = format!("/body/p[{}]", index + 1);
            let paragraph = file.get(path.as_str()).unwrap();
            let runs = paragraph
                .view()
                .children()
                .map(|run| {
                    run.unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .unwrap_or_default()
                        .into_owned()
                })
                .collect::<String>();
            assert_eq!(runs, text, "{name} {path}");
            paragraphs += 1;
        }
    }
    assert!(files > 25, "too few DOC files read: {files}");
    eprintln!("compared {paragraphs} paragraphs over {files} DOC files");
    assert!(
        paragraphs > 200,
        "too few paragraphs compared: {paragraphs}"
    );
}

fn layout_doc(index: usize, formatting: ParagraphFormatting) -> File {
    let mut writer = litchi_doc::Builder::new();
    writer.add_paragraph("first").unwrap();
    writer
        .add_paragraph_runs(
            vec![(
                format!("second {index} {}", "文📝".repeat(index)),
                CharacterFormatting::default(),
            )],
            formatting,
        )
        .unwrap();
    writer.add_paragraph("last").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    open_bytes(output.into_inner()).unwrap()
}

#[test]
fn direct_paragraph_layout_survives_reopen_and_is_idempotent() {
    use litchi_ops::Key;
    let path = "/body/p[2]";
    for i in 1..=24 {
        let flag = i % 2 == 0;
        let file = layout_doc(
            i,
            ParagraphFormatting {
                keep_with_next: Some(!flag),
                keep: Some(!flag),
                page_break_before: Some(!flag),
                left_indent: Some(500),
                space_after: Some(700),
                ..Default::default()
            },
        );
        let align = [
            "center",
            "right",
            "justify",
            "distribute",
            "mediumKashida",
            "indented",
            "highKashida",
            "lowKashida",
            "thaiDistribute",
        ][(i - 1) % 9];
        for (key, value) in [
            ("align", align.to_owned()),
            ("spaceBefore", format!("{i}pt")),
            ("spaceAfter", format!("{i}.5pt")),
            ("indent", format!("{i}pt")),
            ("rightIndent", format!("{i}.25pt")),
            ("firstLineIndent", format!("-{i}pt")),
            ("keepNext", flag.to_string()),
            ("keepLines", flag.to_string()),
            ("pageBreakBefore", flag.to_string()),
        ] {
            let props = litchi_ops::Props::new().with(Key::wire(key), value.clone());
            let edited = reopen(&file.set(path, props.clone()).unwrap());
            assert_eq!(
                prop(&edited, path, key).as_deref(),
                Some(value.as_str()),
                "{i} {key}"
            );
            for neighbour in ["/body/p[1]", "/body/p[3]"] {
                assert_eq!(prop(&edited, neighbour, key), prop(&file, neighbour, key));
            }
            assert_eq!(body_texts(&edited), body_texts(&file));
            assert_eq!(
                edited.set(path, props).unwrap().to_bytes().unwrap(),
                edited.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn paragraph_layout_replays_without_leaking_into_later_paragraphs() {
    use litchi_ops::{BatchMode, Key, create};
    let file = layout_doc(2, ParagraphFormatting::default());
    let before = file.to_bytes().unwrap();
    let commit = file
        .edit(|tx| {
            tx.set("/body/p[1]", props! {Key::wire("align") => "center"})?;
            tx.set(
                "/body/p[1]",
                props! {
                    Key::wire("text") => "longer first paragraph",
                    Key::wire("align") => "right",
                    Key::wire("spaceBefore") => "12pt",
                    Key::wire("spaceAfter") => "6pt",
                    Key::wire("indent") => "36pt",
                    Key::wire("rightIndent") => "18pt",
                    Key::wire("firstLineIndent") => "-9pt",
                    Key::wire("keepNext") => true,
                    Key::wire("keepLines") => true,
                    Key::wire("pageBreakBefore") => true,
                },
            )?;
            tx.set("/body/p[2]", props! {Key::wire("keepNext") => true})?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let edited = reopen(commit.file());
    assert_eq!(text(&edited, "/body/p[1]"), "longer first paragraph");
    // Replacing the text placed it in a separate piece from its mark.
    assert_eq!(
        edited
            .set("/body/p[1]", props! {Key::wire("align") => "center"})
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "align").as_deref(),
        Some("right")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let dump = edited.dump().unwrap();
    let rebuilt = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let reopened = reopen(&rebuilt);
    assert_eq!(body_texts(&reopened), body_texts(&edited));
    assert_eq!(prop(&reopened, "/body/p[2]", "indent"), None);
    assert_eq!(
        prop(&reopened, "/body/p[1]", "firstLineIndent").as_deref(),
        Some("-9pt")
    );
    assert_eq!(
        prop(&reopened, "/body/p[2]", "keepNext").as_deref(),
        Some("true")
    );
    assert_eq!(reopened.dump().unwrap().items(), dump.items());
}

#[test]
fn paragraph_layout_refuses_invalid_and_ambiguous_assignments_atomically() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    let file = layout_doc(
        1,
        ParagraphFormatting {
            left_indent_chars: Some(100),
            space_before_auto: Some(true),
            ..Default::default()
        },
    );
    let original = file.to_bytes().unwrap();
    for (key, bad) in [
        ("align", "outside"),
        ("indent", "-1585pt"),
        ("firstLineIndent", "1585pt"),
        ("rightIndent", "1emu"),
        ("spaceBefore", "-1pt"),
        ("spaceAfter", "31681"),
        ("spaceAfter", "1584.01pt"),
        ("spaceBefore", "0.01pt"),
        ("spaceAfter", "1.5"),
        ("keepNext", "maybe"),
        ("keepLines", "maybe"),
        ("pageBreakBefore", "maybe"),
    ] {
        let error = file
            .set("/body/p[1]", props! {Key::wire(key) => bad})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}");
    }
    let props = Props::new()
        .with(Key::wire("align"), "center")
        .with(Key::wire("indent"), "5pt");
    for target in ["/body/p[1]/r[1]", "/body/p[2]", "/body > p"] {
        let err = file.set(target, props.clone()).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability, "{target}");
    }
    let mut first = BatchItem::new("set");
    first.path = Some("/body/p[1]".into());
    first.props = Some(props);
    let mut second = BatchItem::new("set");
    second.path = Some("/body/p[2]".into());
    second.props = Some(Props::new().with(Key::wire("spaceBefore"), "6pt"));
    assert!(file.batch(&[first, second], BatchMode::Atomic).is_err());
    assert_eq!(file.to_bytes().unwrap(), original);
    let edited = reopen(
        &file
            .set("/body > p", props! {Key::wire("keepLines") => true})
            .unwrap(),
    );
    for i in 1..=3 {
        assert_eq!(
            prop(&edited, &format!("/body/p[{i}]"), "keepLines").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn layout_cannot_end_a_paragraph_at_an_internal_piece_boundary() {
    use litchi_ops::Key;
    let bytes = include_bytes!("../../../test-data/ole/doc/HeaderFooterUnicode.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let path = "/body/p[6]";
    assert!(text(&file, path).contains("big"));
    let error = file
        .set(path, props! {Key::wire("keepLines") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn tracked_character_formatting_blocks_only_intersecting_layout() {
    use litchi_doc::writer::FormattingRevision;
    use litchi_ops::Key;
    let mut writer = litchi_doc::Builder::new();
    writer.add_paragraph("Start").unwrap();
    writer
        .add_paragraph_with_format(
            "Content",
            CharacterFormatting {
                bold: Some(true),
                formatting_revision: Some(FormattingRevision::new("Alice")),
                preserved_properties_for_revision: Some(Box::new(CharacterFormatting {
                    bold: Some(false),
                    ..Default::default()
                })),
                ..Default::default()
            },
            ParagraphFormatting::default(),
        )
        .unwrap();
    writer.add_paragraph("Last").unwrap();
    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let source = bytes.into_inner();
    let file = open_bytes(source.clone()).unwrap();
    let error = file
        .set("/body/p[2]/r[1]", props! {Key::wire("highlight")=>"yellow"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    for path in ["/body/p[2]", "/body > p"] {
        let error = file
            .set(path, props! {Key::wire("align")=>"center"})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
    assert_eq!(file.to_bytes().unwrap(), source);
    let edited = reopen(
        &file
            .set("/body/p[1]", props! {Key::wire("align")=>"right"})
            .unwrap(),
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "align").as_deref(),
        Some("right")
    );
}

#[test]
fn plain_doc_dump_uses_the_original_text_commands_and_fits_a_default_batch() {
    use litchi_ops::{BatchMode, Key};
    let mut writer = litchi_doc::Builder::new();
    for index in 0..200 {
        writer.add_paragraph(&format!("Paragraph{index}")).unwrap();
    }
    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes.into_inner()).unwrap();
    let dump = file.dump().unwrap();
    let items = dump.items();
    assert_eq!(items.len(), 201);
    assert_eq!(items[0].command.as_str(), "meta");
    assert_eq!(items[1].path.as_deref(), Some("/body/p[1]"));
    for (index, item) in items[1..].iter().enumerate() {
        assert_eq!(
            item.command.as_str(),
            if index == 0 { "set" } else { "add" }
        );
        let props = item.props.as_ref().unwrap();
        assert_eq!(props.len(), 1);
        assert_eq!(
            props.get(Key::wire("text")).unwrap().to_string(),
            format!("Paragraph{index}")
        );
    }
    let replay = litchi_ops::create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(items, BatchMode::Atomic)
        .unwrap();
    let rebuilt = reopen(replay.file());
    assert_eq!(body_texts(&rebuilt), body_texts(&file));
    assert_eq!(rebuilt.dump().unwrap().items(), items);
}

#[test]
fn layout_and_style_refuse_an_overriding_paragraph_style_atomically() {
    use litchi_doc::{StyleKind, writer::StyleDefinition};
    use litchi_ops::Key;
    let mut writer = litchi_doc::Builder::new();
    let style = writer
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Decorated")
                .with_base_style(0)
                .with_property_sets(vec![vec![5, 36, 1], vec![]]),
        )
        .unwrap();
    writer.add_paragraph("First").unwrap();
    writer
        .add_paragraph_with_format(
            "Content",
            CharacterFormatting::default(),
            ParagraphFormatting {
                style_index: Some(style),
                ..Default::default()
            },
        )
        .unwrap();
    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let source = bytes.into_inner();
    let file = open_bytes(source.clone()).unwrap();
    let path = "/body/p[2]";
    assert_eq!(prop(&file, path, "styleName").as_deref(), Some("Decorated"));
    for alias in ["style", "styleName", "styleId"] {
        let error = file
            .set(
                path,
                props! {Key::wire(alias) => "Normal", Key::wire("align") => "center"},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
    let error = file
        .set(
            "/body/p[1]",
            props! {
                Key::wire("style") => "Normal",
                Key::wire("styleId") => "Decorated",
                Key::wire("align") => "center"
            },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(file.to_bytes().unwrap(), source);
    let edited = reopen(
        &file
            .set(
                "/body/p[1]",
                props! { Key::wire("style")=>"Decorated",
                Key::wire("align")=>"center", Key::wire("keepLines")=>false },
            )
            .unwrap(),
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "styleName").as_deref(),
        Some("Decorated")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "keepLines").as_deref(),
        Some("false")
    );
}

#[test]
fn doc_layout_requires_exact_twips_before_unit_rounding() {
    use litchi_ops::Key;
    let file = layout_doc(0, ParagraphFormatting::default());
    for (key, value) in [
        ("spaceAfter", "1584.00001pt"),
        ("indent", "-1584.00001pt"),
        ("rightIndent", "0.00001pt"),
        ("spaceBefore", "0.00001pt"),
        ("firstLineIndent", "1584.00001pt"),
        ("spaceBefore", "12.00001pt"),
        ("indent", "1e-2"),
        ("indent", "-0.000000000000000001in"),
        ("spaceAfter", "1584.0000000000000000000001pt"),
        ("spaceBefore", "4.0000000000000000000001"),
    ] {
        assert_eq!(
            file.set("/body/p[1]", props! {Key::wire(key)=>value})
                .unwrap_err()
                .code(),
            Code::InvalidValue,
            "{key} {value}"
        );
    }
    for (key, value, expected) in [
        ("spaceAfter", "1584.00000pt", "1584pt"),
        ("indent", "-2.54cm", "-72pt"),
        ("rightIndent", "1e-1in", "7.2pt"),
        ("spaceBefore", "4e1", "2pt"),
        ("firstLineIndent", "-635emu", "-0.05pt"),
    ] {
        let edited = reopen(
            &file
                .set("/body/p[1]", props! {Key::wire(key)=>value})
                .unwrap(),
        );
        assert_eq!(prop(&edited, "/body/p[1]", key).as_deref(), Some(expected));
    }
}

#[path = "doc_unified_p0/layout.rs"]
mod layout;

#[test]
fn body_run_effects_round_trip_without_moving_text_or_changing_neighbours() {
    use litchi_ops::Key;

    let path = "/body/p[2]/r[2]";
    for input in [rich_doc(), story_doc()] {
        let file = open_bytes(input.clone()).unwrap();
        let target = if body_texts(&file)[0] == "Body" {
            "/body/p[1]/r[1]"
        } else {
            path
        };
        for key in [
            "strike",
            "dstrike",
            "caps",
            "smallcaps",
            "vanish",
            "outline",
            "shadow",
            "emboss",
            "imprint",
            "highlight",
        ] {
            let (on, off) = if key == "highlight" {
                ("darkCyan", "none")
            } else {
                ("true", "false")
            };
            let set = |f: &File, value| f.set(target, props! {Key::wire(key) => value}).unwrap();
            assert_eq!(set(&file, off).to_bytes().unwrap(), input);
            let edited = reopen(&set(&file, on));
            assert_eq!(prop(&edited, target, key).as_deref(), Some(on), "{key}");
            assert_eq!(body_texts(&edited), body_texts(&file));
            assert_eq!(
                set(&edited, on).to_bytes().unwrap(),
                edited.to_bytes().unwrap()
            );
            if target == path {
                for neighbour in ["/body/p[2]/r[1]", "/body/p[2]/r[3]"] {
                    assert_eq!(prop(&edited, neighbour, key), prop(&file, neighbour, key));
                }
            }
            let cleared = reopen(&set(&edited, off));
            assert_eq!(prop(&cleared, target, key).as_deref(), Some(off), "{key}");
            assert_eq!(
                set(&cleared, off).to_bytes().unwrap(),
                cleared.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn effects_validate_tokens_exclusive_pairs_and_run_scope_atomically() {
    use litchi_ops::Key;
    let source = rich_doc();
    let file = open_bytes(source.clone()).unwrap();
    let path = "/body/p[1]/r[1]";
    for (target, key, value) in [
        ("/body/p[1]", "caps", "true"),
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]", "strike", "true"),
        (path, "highlight", "neon"),
        (path, "shadow", "maybe"),
    ] {
        assert!(file.set(target, props! {Key::wire(key) => value}).is_err());
    }
    for (first, second) in [
        ("caps", "smallcaps"),
        ("strike", "dstrike"),
        ("emboss", "imprint"),
        ("shadow", "emboss"),
    ] {
        let error = file
            .set(
                path,
                props! {Key::wire(first) => true, Key::wire(second) => true},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        let one = file.set(path, props! {Key::wire(first) => true}).unwrap();
        let two = reopen(
            &one.set(
                path,
                props! {Key::wire(second) => true, Key::wire(first) => false},
            )
            .unwrap(),
        );
        assert_eq!(prop(&two, path, first).as_deref(), Some("false"));
        assert_eq!(prop(&two, path, second).as_deref(), Some("true"));
    }
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn effects_on_ansi_unicode_and_complex_pieces_leave_text_intact() {
    use litchi_ops::Key;
    let target = "/body/p[1]/r[1]";
    for data in [
        include_bytes!("../../../test-data/ole/doc/NoHeadFoot.doc").as_slice(),
        include_bytes!("../../../test-data/ole/doc/HeaderFooterUnicode.doc").as_slice(),
        include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/edits.doc").as_slice(),
        include_bytes!("../../../test-data/ole/doc/commented-table.doc").as_slice(),
    ] {
        let source = open_bytes(data).unwrap();
        let result = reopen(
            &source
                .set(
                    target,
                    props! {
                        Key::wire("outline") => true,
                        Key::wire("kern") => 20,
                        Key::wire("highlight") => "yellow",
                    },
                )
                .unwrap(),
        );
        assert_eq!(body_texts(&source), body_texts(&result));
        assert_eq!(prop(&result, target, "kern").as_deref(), Some("20"));
        assert_eq!(prop(&result, target, "outline").as_deref(), Some("true"));
        assert_eq!(
            prop(&result, target, "highlight").as_deref(),
            Some("yellow")
        );
    }
    let legacy = include_bytes!("../../../test-data/ole/doc/word6-no-table-stream.doc");
    let source = open_bytes(legacy.to_vec()).unwrap();
    let error = source
        .set(target, props! {Key::wire("outline")=>true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(source.to_bytes().unwrap(), legacy);
}

#[test]
fn add_formatted_run_preserves_neighbours_and_undo() {
    use litchi_ops::Key;
    let base = open_bytes(rich_doc()).unwrap();
    let run = NewNode::wire("run")
        .at(Placement::after("/body/p[2]/r[2]").unwrap())
        .prop(Key::wire("text"), "🌲new")
        .prop(Key::wire("font"), "Arial")
        .prop(Key::wire("size"), "18pt")
        .prop(Key::wire("bold"), false)
        .prop(Key::wire("italic"), true)
        .prop(Key::wire("underline"), "double")
        .prop(Key::wire("strike"), true)
        .prop(Key::wire("highlight"), "yellow")
        .prop(Key::wire("charSpacing"), "-0.5pt")
        .prop(Key::wire("color"), "123456")
        .prop(Key::wire("vertAlign"), "super");
    let path = "/body/p[2]/r[3]";
    let edit = base
        .edit(|tx| {
            assert_eq!(tx.add("/body/p[2]", run)?.to_string(), path);
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let saved = reopen(edit.file());
    assert_eq!(text(&saved, "/body/p[2]"), "plain bold🌲new tail");
    assert_eq!(text(&saved, path), "🌲new");
    for (key, value) in [
        ("font", "Arial"),
        ("size", "18pt"),
        ("bold", "false"),
        ("italic", "true"),
        ("underline", "double"),
        ("strike", "true"),
        ("highlight", "yellow"),
        ("charSpacing", "-0.5pt"),
        ("color", "#123456"),
        ("superscript", "true"),
    ] {
        assert_eq!(prop(&saved, path, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(
        prop(&saved, "/body/p[2]/r[2]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(text(&saved, "/body/p[2]/r[4]"), " tail");
    assert_eq!(
        prop(&saved, "/body/p[2]/r[4]", "italic").as_deref(),
        Some("true")
    );
    assert_eq!(text(&saved, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "a1");
    let restored = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), base.to_bytes().unwrap());
}

#[test]
fn add_run_reports_the_saved_range_and_rejects_invalid_placements() {
    use litchi_ops::{EditOptions, Key, path::Position, transaction::SemanticLimits};
    let base = open_bytes(rich_doc()).unwrap();
    let run = || NewNode::wire("r").prop(Key::wire("text"), "!");
    for (placement, expected) in [
        (Placement::Start, "!first"),
        (Placement::Position(Position::new(1)), "first!"),
        (Placement::End, "first!"),
    ] {
        let added = base.add("/body/p[1]", run().at(placement)).unwrap();
        assert_eq!(added.path.to_string(), "/body/p[1]/r[1]");
        assert_eq!(text(&reopen(&added), "/body/p[1]/r[1]"), expected);
    }
    let blank = base.add("/body/p[5]", run()).unwrap();
    assert_eq!(text(&reopen(&blank), "/body/p[5]/r[1]"), "!");
    for bad in [
        run().at(Placement::before("/body/p[2]/r[1]").unwrap()),
        run().at(Placement::Position(Position::new(2))),
        run().prop(Key::wire("style"), "Normal"),
        run().prop(Key::wire("rStyle"), "Normal"),
        run()
            .prop(Key::wire("caps"), true)
            .prop(Key::wire("smallcaps"), true),
        NewNode::wire("r").prop(Key::wire("text"), "a\rb"),
    ] {
        assert!(base.add("/body/p[1]", bad).is_err());
    }
    for limits in [
        SemanticLimits::builder().max_operations(1).unwrap(),
        SemanticLimits::builder().max_staged_bytes(2).unwrap(),
    ] {
        let options = EditOptions::new().semantic_limits(limits.build().unwrap());
        let error = base
            .edit_with_options(options, |tx| {
                tx.add("/body/p[1]", run().prop(Key::wire("font"), "Arial"))
            })
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
    }
    assert_eq!(text(&base, "/body/p[1]"), "first");
}

#[test]
fn formatted_insert_is_one_reversible_edit() {
    use litchi_ops::Key;
    let base = open_bytes(rich_doc()).unwrap();
    let paragraph = NewNode::wire("paragraph")
        .at(Placement::Start)
        .prop(Key::wire("text"), "New 🌳 text")
        .prop(Key::wire("style"), "Normal")
        .prop(Key::wire("align"), "right")
        .prop(Key::wire("hangingIndent"), "12pt")
        .prop(Key::wire("spaceAfter"), "3pt")
        .prop(Key::wire("keepNext"), true)
        .prop(Key::wire("widowControl"), false)
        .prop(Key::wire("outlineLvl"), 3)
        .prop(Key::wire("font"), "Arial")
        .prop(Key::wire("size"), "18pt")
        .prop(Key::wire("bold"), true)
        .prop(Key::wire("italic"), true)
        .prop(Key::wire("color"), "123456")
        .prop(Key::wire("underline"), "double")
        .prop(Key::wire("highlight"), "yellow")
        .prop(Key::wire("caps"), true)
        .prop(Key::wire("charSpacing"), "-0.5pt")
        .prop(Key::wire("vertAlign"), "super");
    let edit = base
        .edit(|tx| {
            tx.add("/body", paragraph)?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let saved = reopen(edit.file());
    let p = "/body/p[1]";
    assert_eq!(text(&saved, p), "New 🌳 text");
    assert_eq!(&body_texts(&saved)[1..], body_texts(&base));
    for (key, value) in [
        ("align", "right"),
        ("firstLineIndent", "-12pt"),
        ("hangingIndent", "12pt"),
        ("spaceAfter", "3pt"),
        ("keepNext", "true"),
        ("widowControl", "false"),
        ("outlineLvl", "3"),
    ] {
        assert_eq!(prop(&saved, p, key).as_deref(), Some(value), "{key}");
        assert_eq!(prop(&saved, "/body/p[2]", key), prop(&base, p, key));
    }
    for (key, value) in [
        ("font", "Arial"),
        ("size", "18pt"),
        ("bold", "true"),
        ("italic", "true"),
        ("color", "#123456"),
        ("underline", "double"),
        ("highlight", "yellow"),
        ("caps", "true"),
        ("charSpacing", "-0.5pt"),
        ("superscript", "true"),
    ] {
        assert_eq!(
            prop(&saved, "/body/p[1]/r[1]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    let restored = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), base.to_bytes().unwrap());
}

#[test]
fn paragraph_flags_keep_explicit_off_and_layout_limits() {
    use litchi_ops::{Key, Props};
    let mut file = layout_doc(1, ParagraphFormatting::default());
    let source = body_texts(&file);
    let p = "/body/p[2]";
    for enabled in [false, true, false] {
        let mut settings = Props::new();
        let keys = [
            "widowControl",
            "contextualSpacing",
            "spaceBeforeAuto",
            "spaceAfterAuto",
            "kinsoku",
            "wordWrap",
            "overflowPunct",
            "topLinePunct",
            "autoSpaceDE",
            "autoSpaceDN",
            "suppressLineNumbers",
            "suppressAutoHyphens",
            "suppressOverlap",
            "mirrorIndents",
        ];
        for key in keys {
            settings.push(Key::wire(key), enabled);
        }
        file = reopen(&file.set(p, settings.clone()).unwrap());
        for key in keys {
            assert_eq!(prop(&file, p, key), Some(enabled.to_string()), "{key}");
        }
        assert_eq!(
            file.set(p, settings).unwrap().to_bytes().unwrap(),
            file.to_bytes().unwrap()
        );
    }
    for (key, bad) in [
        ("outlineLvl", "10"),
        ("outlineLvl", "-1"),
        ("widowControl", "maybe"),
        ("hangingIndent", "-2pt"),
    ] {
        assert_eq!(
            file.set(p, props! {Key::wire(key)=>bad})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    assert!(
        file.add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "ignored")
                .prop(Key::wire("firstLineIndent"), "5pt")
                .prop(Key::wire("hangingIndent"), "1pt")
        )
        .is_err()
    );
    assert_eq!(body_texts(&file), source);
}

#[test]
fn script_and_underline_use_the_run_span() {
    use litchi_ops::Key;
    let mut file = open_bytes(rich_doc()).unwrap();
    let original = body_texts(&file);
    let r = "/body/p[2]/r[2]";
    for style in ["words", "dotted", "double", "single"] {
        file = reopen(&file.set(r, props! {Key::wire("underline")=>style}).unwrap());
        assert_eq!(prop(&file, r, "underline").as_deref(), Some(style));
    }
    for key in ["superscript", "subscript"] {
        file = reopen(&file.set(r, props! {Key::wire(key)=>true}).unwrap());
        assert_eq!(prop(&file, r, key).as_deref(), Some("true"));
        assert_eq!(prop(&file, "/body/p[2]/r[1]", key), None);
    }
    file = reopen(
        &file
            .set(r, props! {Key::wire("vertAlign")=>"baseline"})
            .unwrap(),
    );
    assert_eq!(prop(&file, r, "subscript"), None);
    assert_eq!(prop(&file, r, "superscript"), None);
    assert_eq!(body_texts(&file), original);
}

#[test]
fn underline_readback_tracks_replaced_utf16_ranges() {
    use litchi_ops::Key;
    let original = open_bytes(rich_doc()).unwrap();
    let edited = original
        .set(
            "/body/p[2] > r",
            props! { Key::wire("text") => "Ω🌳", Key::wire("underline") => "double" },
        )
        .unwrap();
    let saved = reopen(&edited);
    assert_eq!(text(&saved, "/body/p[2]"), "Ω🌳Ω🌳Ω🌳");
    for index in 1..=3 {
        let run = format!("/body/p[2]/r[{index}]");
        assert_eq!(prop(&saved, &run, "underline").as_deref(), Some("double"));
    }
}

#[test]
fn script_slots_and_offsets_are_local_reversible_and_validated() {
    use litchi_ops::Key;
    let source = rich_doc();
    let file = open_bytes(source.clone()).unwrap();
    let run = "/body/p[2]/r[2]";
    let settings = [
        ("rtl", "true"),
        ("bold.cs", "false"),
        ("italic.cs", "true"),
        ("size.cs", "15.5pt"),
        ("font.latin", "Arial"),
        ("font.ea", "Courier New"),
        ("font.cs", "Arial"),
        ("position", "-1.5pt"),
        ("kern", "24"),
        ("fill", "#30B090"),
        ("noproof", "true"),
    ];
    let props = || {
        settings
            .into_iter()
            .map(|(key, value)| (Key::wire(key), value))
            .collect::<litchi_ops::Props<'_>>()
    };
    let commit = file
        .edit(|tx| {
            tx.set(run, props())?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let edited = reopen(commit.file());
    assert_eq!(body_texts(&file), body_texts(&edited));
    assert_eq!(prop(&edited, run, "direction").as_deref(), Some("rtl"));
    for (key, value) in settings {
        assert_eq!(prop(&edited, run, key).as_deref(), Some(value), "{key}");
        for other in ["/body/p[2]/r[1]", "/body/p[2]/r[3]"] {
            assert_eq!(prop(&edited, other, key), prop(&file, other, key));
        }
    }
    assert_eq!(
        edited.set(run, props()).unwrap().to_bytes().unwrap(),
        edited.to_bytes().unwrap()
    );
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
    for (key, bad) in [
        ("kern", "3277"),
        ("size.cs", "12.25pt"),
        ("position", "0.1pt"),
        ("direction", "vertical"),
        ("font.cs", "Missing font"),
        ("font.asciiTheme", "minorAscii"),
        ("w14glow", "true"),
        ("specVanish", "true"),
    ] {
        assert!(
            file.set(run, props! {Key::wire(key)=>bad}).is_err(),
            "{key}"
        );
    }
}

#[test]
fn paragraph_direction_and_line_rule_are_independent_of_run_formatting() {
    use litchi_doc::writer::LineSpacing;
    use litchi_ops::{BatchMode, Key, create};
    let file = layout_doc(
        2,
        ParagraphFormatting {
            line_spacing: Some(LineSpacing::one_and_half()),
            ..Default::default()
        },
    );
    let path = "/body/p[2]";
    let run = "/body/p[2]/r[1]";
    let a = file
        .set(
            path,
            props! {Key::wire("direction")=>"rtl",Key::wire("lineRule")=>"exact",Key::wire("fill")=>"#AA5533"},
        )
        .unwrap();
    let edited = reopen(
        &a.set(
            run,
            props! {
                Key::wire("direction") => "ltr",
                Key::wire("size.cs") => "14pt",
                Key::wire("shading") => "FFFF00",
                Key::wire("noproof") => true,
            },
        )
        .unwrap(),
    );
    assert_eq!(prop(&edited, path, "lineSpacing").as_deref(), Some("18pt"));
    assert_eq!(prop(&edited, path, "fill").as_deref(), Some("#AA5533"));
    assert_eq!(prop(&edited, run, "fill").as_deref(), Some("#FFFF00"));
    assert_eq!(prop(&edited, path, "rtl").as_deref(), Some("true"));
    assert_eq!(prop(&edited, run, "rtl").as_deref(), Some("false"));
    assert_eq!(
        prop(&edited, "/body/p[3]", "direction"),
        prop(&file, "/body/p[3]", "direction")
    );
    assert_eq!(
        edited
            .set(
                path,
                props! {Key::wire("rtl")=>true,Key::wire("lineRule")=>"exact",Key::wire("fill")=>"#AA5533"}
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        edited.to_bytes().unwrap()
    );
    let dump = edited.dump().unwrap();
    let rebuilt = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let copy = reopen(&rebuilt);
    for (target, key) in [
        (path, "direction"),
        (path, "lineRule"),
        (path, "fill"),
        (run, "fill"),
        (run, "direction"),
        (run, "size.cs"),
        (run, "noproof"),
    ] {
        assert_eq!(
            prop(&copy, target, key),
            prop(&edited, target, key),
            "{target} {key}"
        );
    }
}
