//! Characters of symbol fonts (`w:sym`) count as text wherever a DOCX edit
//! replaces, compares or searches text.
#![cfg(feature = "docx")]

use std::io::{Cursor, Read as _, Write as _};

use litchi_ops::{BatchItem, BatchMode, File, Key, NewNode, Props};

const SYMBOL: &str = r#"<w:sym w:font="Wingdings" w:char="F0FE"/>"#;

fn add(file: File, parent: &str, kind: &str, props: &[(&str, &str)]) -> File {
    let node = NewNode::wire(kind.to_owned())
        .with_props(Props::from_wire(props.iter().copied()))
        .unwrap();
    file.add(parent, node)
        .unwrap_or_else(|error| panic!("{kind}: {error}"))
        .into_file()
}

/// Every kind of text owner with the text `a`, symbol, `b` in one run. The
/// marker written through the API is replaced in the saved parts.
fn fixture() -> File {
    let mark = [("text", "aMARKb")];
    let file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let file = add(file, "/body", "paragraph", &mark);
    let file = add(file, "/body", "paragraph", &[("text", "plain")]);
    let file = add(file, "/body", "table", &[("rows", "1"), ("cols", "2")]);
    let file = file
        .set("/body/tbl[1]/tr[1]/tc[1]", Props::from_wire(mark))
        .unwrap();
    let file = add(file, "/body", "sdt", &mark);
    let file = add(
        file,
        "/body/p[2]",
        "hyperlink",
        &[("text", "aMARKb"), ("url", "https://example.test/")],
    );
    let file = add(file, "/", "header", &mark);
    let file = add(file, "/", "footer", &mark);
    let file = add(file, "/body/p[2]", "footnote", &mark);
    let file = add(
        file,
        "/body/p[2]",
        "comment",
        &[("text", "aMARKb"), ("author", "x")],
    );
    let file = add(
        file,
        "/body",
        "textbox",
        &[("text", "aMARKb"), ("width", "5cm"), ("height", "2cm")],
    );
    rewrite(&file, |xml| {
        xml.replace(
            "MARK",
            &format!(r#"</w:t>{SYMBOL}<w:t xml:space="preserve">"#),
        )
    })
}

fn rewrite(file: &File, change: impl Fn(&str) -> String) -> File {
    let mut source = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut member = source.by_index(index).unwrap();
        let name = member.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        member.read_to_end(&mut bytes).unwrap();
        if name.starts_with("word/")
            && let Ok(xml) = std::str::from_utf8(&bytes)
        {
            bytes = change(xml).into_bytes();
        }
        target
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        target.write_all(&bytes).unwrap();
    }
    litchi_ops::open_bytes(target.finish().unwrap().into_inner()).unwrap()
}

/// A document with `body` in place of the paragraphs.
fn body(body: &str) -> File {
    let file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let file = add(file, "/body", "paragraph", &[("text", "BODY")]);
    rewrite(&file, |xml| {
        let Some(at) = xml.find("BODY") else {
            return xml.to_owned();
        };
        let start = xml[..at].rfind("<w:p>").unwrap();
        let end = at + xml[at..].find("</w:p>").unwrap() + "</w:p>".len();
        format!("{}{body}{}", &xml[..start], &xml[end..])
    })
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

fn xml(file: &File) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut xml = String::new();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn set(file: &File, path: &str, value: &str) -> File {
    file.set(path, Props::from_wire([("text", value)]))
        .unwrap_or_else(|error| panic!("{path}: {error}"))
}

#[test]
fn text_replaces_the_symbols_of_every_text_owner() {
    let file = fixture();
    let before = file.to_bytes().unwrap();
    for path in [
        "/body/p[1]",
        "/body/p[1]/r[1]",
        "/body/p[2]/hyperlink[1]",
        "/body/tbl[1]/tr[1]/tc[1]",
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]",
        "/body/sdt[1]",
        "/body/sdt[1]/p[1]",
        "/header[1]",
        "/header[1]/p[1]",
        "/header[1]/p[1]/r[1]",
        "/footer[1]",
        "/footer[1]/p[1]",
        "/footnote[1]",
        "/comments/comment[1]",
        "/body/textbox[1]",
    ] {
        let shown = text(&file, path);
        assert_eq!(shown.trim_start(), "a\u{f0fe}b", "{path}");
        assert_eq!(
            set(&file, path, &shown).to_bytes().unwrap(),
            before,
            "{path}"
        );
        for value in ["new", "a longer text", "", "x\u{f0fe}"] {
            if value.is_empty() && path.contains("comment") {
                continue;
            }
            let edit = file
                .edit(|tx| tx.set(path, Props::from_wire([("text", value)])).map(drop))
                .unwrap_or_else(|error| panic!("{path} = {value:?}: {error}"));
            let saved = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
            assert_eq!(text(&saved, path).trim_start(), value, "{path}");
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before,
                "{path}"
            );
        }
    }
}

#[test]
fn a_symbol_keeps_its_markup_where_the_new_text_has_it() {
    let run = |content: &str| format!("<w:r>{content}</w:r>");
    let word = |text: &str| run(&format!(r#"<w:t xml:space="preserve">{text}</w:t>"#));
    let symbol = run(SYMBOL);
    for (runs, value, kept) in [
        (symbol.clone() + &word(" Label"), "\u{f0fe} Other label", 1),
        (word("Label ") + &symbol, "Another label \u{f0fe}", 1),
        (
            symbol.clone() + &word(" to ") + &symbol + &symbol,
            "\u{f0fe} or \u{f0fe}\u{f0fe}",
            3,
        ),
        (symbol.clone() + &word("abc"), "hello", 0),
        (word("abc") + &symbol, "hello, longer", 0),
        (word("abc") + &symbol + &symbol, "abc\u{f0fe}", 1),
        (symbol.clone(), "hello", 0),
        (symbol.clone() + &symbol, "\u{f0fe}x", 1),
        (symbol.clone(), "\u{f0fe}\u{f0fe}", 0),
    ] {
        let file = body(&format!("<w:p>{runs}</w:p>"));
        let edited = set(&file, "/body/p[1]", value);
        assert_eq!(text(&edited, "/body/p[1]"), value, "{runs}");
        let xml = xml(&edited);
        assert_eq!(xml.matches("<w:sym ").count(), kept, "{runs}: {xml}");
        // Text never lands in the run of a symbol that has text beside it.
        if runs.contains("abc") && kept == 0 {
            assert!(xml.contains(&format!("<w:t>{value}</w:t>")), "{xml}");
        }
    }
}

#[test]
fn a_replaced_symbol_leaves_the_words_beside_a_marker_alone() {
    let marker = r#"<w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/>"#;
    let file = body(&format!(
        r#"<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r><w:r>{SYMBOL}</w:r><w:r><w:t xml:space="preserve"> where</w:t></w:r>{marker}<w:r><w:t xml:space="preserve"> it is</w:t></w:r></w:p>"#
    ));
    let edited = set(&file, "/body/p[1]", "see X where it is");
    assert_eq!(text(&edited, "/body/p[1]"), "see X where it is");
    let xml = xml(&edited);
    assert!(
        xml.contains(&format!(" where</w:t></w:r>{marker}")),
        "{xml}"
    );
}

#[test]
fn symbols_in_batches_and_in_their_long_form_are_replaced() {
    let long =
        r#"<w:p><w:r><w:t>a</w:t><w:sym w:font="Wingdings" w:char="F0FE"></w:sym></w:r></w:p>"#;
    let short = format!("<w:p><w:r>{SYMBOL}</w:r><w:r><w:t>b</w:t></w:r></w:p>");
    let file = body(&(long.to_owned() + &short + "<w:p><w:r><w:t>c</w:t></w:r></w:p>"));
    assert_eq!(text(&file, "/body/p[1]"), "a\u{f0fe}");
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            for (path, value) in [
                ("/body/p[1]", "one"),
                ("/body/p[2]", "two"),
                ("/body/p[3]", "three"),
                ("/body/p[2]", "two again"),
            ] {
                tx.set(path, Props::from_wire([("text", value)]))?;
            }
            Ok(())
        })
        .unwrap();
    for (path, value) in [
        ("/body/p[1]", "one"),
        ("/body/p[2]", "two again"),
        ("/body/p[3]", "three"),
    ] {
        assert_eq!(text(edit.file(), path), value);
    }
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), before);

    // Text and formatting in one command.
    let props = Props::from_wire([("text", "new"), ("align", "center")]);
    let edited = file.set("/body/p[2]", props).unwrap();
    assert_eq!(text(&edited, "/body/p[2]"), "new");
}

#[test]
fn find_replaces_text_beside_a_symbol() {
    let file = body(&format!(
        r#"<w:p><w:r><w:t xml:space="preserve">cat </w:t>{SYMBOL}<w:t xml:space="preserve"> cat</w:t></w:r></w:p>"#
    ));
    let props = Props::from_wire([("find", "cat"), ("replace", "tiger")]);
    let edited = file.set("/body/p[1]", props).unwrap();
    assert_eq!(text(&edited, "/body/p[1]"), "tiger \u{f0fe} tiger");
    assert!(xml(&edited).contains(SYMBOL));
}

#[test]
fn symbols_in_deletions_are_not_shown_and_field_results_show_theirs() {
    let file = body(&format!(
        r#"<w:p><w:r><w:t>a</w:t></w:r><w:del w:id="9" w:author="x"><w:r>{SYMBOL}<w:delText>k</w:delText></w:r></w:del><w:r>{SYMBOL}</w:r></w:p><w:p><w:fldSimple w:instr=" QUOTE x "><w:r><w:t>r</w:t>{SYMBOL}</w:r></w:fldSimple></w:p>"#
    ));
    assert_eq!(text(&file, "/body/p[1]"), "a\u{f0fe}");
    assert_eq!(text(&file, "/body/p[2]"), "r\u{f0fe}");
    assert_eq!(text(&file, "/field[1]"), "r\u{f0fe}");
    assert_eq!(file.text().unwrap().matches('\u{f0fe}').count(), 2);
}

#[test]
fn a_dump_says_that_symbols_lose_their_font() {
    let dump = |content: &str| {
        let file = body(&format!("<w:p><w:r><w:t>a</w:t>{content}</w:r></w:p>"));
        let dump = file.dump().unwrap();
        (dump.items().len(), dump.warnings().len())
    };
    let (plain, none) = dump("<w:t>symbol</w:t>");
    assert_eq!(none, 0);
    assert_eq!(dump(SYMBOL), (plain, 1));
}

fn command(path: &str, value: &str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::new().with(Key::wire("text"), value.to_owned()));
    item
}

#[test]
fn a_command_with_the_shown_text_of_a_run_changes_nothing() {
    let word = |text: &str| format!(r#"<w:t xml:space="preserve">{text}</w:t>"#);
    for (content, shown) in [
        (format!("{SYMBOL}{}", word("cd")), "\u{f0fe}cd"),
        (format!("{}{SYMBOL}", word("cd")), "cd\u{f0fe}"),
        (
            format!("{}{SYMBOL}{}", word("ab "), word(" cd")),
            "ab \u{f0fe} cd",
        ),
        (format!("{}<w:tab/>{}", word("a"), word("b")), "a\tb"),
        (format!("{}<w:br/>{}", word("a"), word("b")), "a\nb"),
        (format!("{}{}", word("a"), word("b")), "ab"),
        (SYMBOL.to_owned(), "\u{f0fe}"),
    ] {
        let run = format!("<w:r>{content}</w:r>");
        for (paragraph, name) in [
            (format!("<w:p>{run}</w:p>"), "direct"),
            (
                format!(r#"<w:p><w:ins w:id="9" w:author="x">{run}</w:ins></w:p>"#),
                "inserted",
            ),
        ] {
            let file = body(&paragraph);
            let path = "/body/p[1]/r[1]";
            assert_eq!(text(&file, path), shown);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let same = file.batch([command(path, shown)], mode).unwrap();
                assert!(!same.diagnostics().changed(), "{name} {shown:?}");
                assert_eq!(
                    same.file().to_bytes().unwrap(),
                    file.to_bytes().unwrap(),
                    "{name} {shown:?}"
                );
            }
        }
    }
}

#[test]
fn a_command_compares_with_the_text_an_earlier_item_staged() {
    let file = body(&format!("<w:p><w:r><w:t>ab</w:t>{SYMBOL}</w:r></w:p>"));
    let path = "/body/p[1]/r[1]";
    let first = file
        .batch([command(path, "new")], BatchMode::Atomic)
        .unwrap();
    // Other text keeps what stands beside it, as with tabs and breaks.
    assert_eq!(text(first.file(), path), "new\u{f0fe}");
    let again = file
        .batch(
            [command(path, "new"), command(path, "new\u{f0fe}")],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(xml(again.file()), xml(first.file()));
    // The text of the source is a change once an item has staged another.
    let back = file
        .batch(
            [command(path, "new"), command(path, "ab\u{f0fe}")],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(text(back.file(), path), "ab\u{f0fe}\u{f0fe}");
}

#[test]
fn removed_runs_hide_their_symbols_and_dumps_do_not_revive_them() {
    for tag in ["del", "moveFrom"] {
        let content = format!(
            r#"<w:p><w:r><w:t>i</w:t></w:r><w:{tag} w:id="9" w:author="x"><w:r>{SYMBOL}<w:delText>k</w:delText></w:r></w:{tag}><w:r>{SYMBOL}<w:t> z</w:t></w:r></w:p>"#
        );
        let cell = format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{content}</w:tc></w:tr></w:tbl><w:p/>"#
        );
        for (file, paragraph) in [
            (body(&content), "/body/p[1]"),
            (body(&cell), "/body/tbl[1]/tr[1]/tc[1]/p[1]"),
        ] {
            assert_eq!(text(&file, paragraph), "i\u{f0fe} z", "{tag}");
            assert_eq!(text(&file, &format!("{paragraph}/r[2]")), "", "{tag}");
            assert_eq!(text(&file, &format!("{paragraph}/r[3]")), "\u{f0fe} z");
            let shown: Vec<_> = file
                .query("run")
                .unwrap()
                .map(|run| {
                    run.unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .unwrap_or_default()
                        .into_owned()
                })
                .collect();
            assert_eq!(shown, ["i", "", "\u{f0fe} z"], "{tag}");
            let dump = file.dump().unwrap();
            let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            assert_eq!(text(replay.file(), paragraph), "i\u{f0fe} z", "{tag}");
        }
    }
}

#[test]
fn a_dump_names_symbols_without_their_font_only_when_it_writes_them() {
    let warned = |content: &str| {
        let dump = body(content).dump().unwrap();
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("symbol fonts"))
    };
    for tag in ["del", "moveFrom"] {
        let removed = format!(
            r#"<w:p><w:r><w:t>i</w:t></w:r><w:{tag} w:id="9" w:author="x"><w:r>{SYMBOL}</w:r></w:{tag}></w:p>"#
        );
        assert!(!warned(&removed), "{tag}");
        assert!(warned(&format!("{removed}<w:p><w:r>{SYMBOL}</w:r></w:p>")));
    }
}
