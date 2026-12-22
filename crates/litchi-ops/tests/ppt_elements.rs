//! Unified PPT element surface: slide comments, table rows,
//! cells and columns, hyperlinks, runs, line breaks, the theme and charts.
//!
//! Every write is checked on the eager and the positional owner, read back
//! after a byte round trip, and the source handle is left unchanged.

#![cfg(feature = "ppt")]

use std::path::PathBuf;

use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

const WITH_COMMENTS: &str = "poi/test-data/slideshow/WithComments.ppt";
const NO_COMMENTS: &str = "poi/test-data/slideshow/basic_test_ppt_file.ppt";

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .expect("PPT fixture")
}

fn eager(bytes: &[u8]) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .expect("open eager PPT")
}

fn each_owner(bytes: &[u8], mut test: impl FnMut(File)) {
    test(eager(bytes));
    let directory = tempfile::tempdir().expect("PPT source directory");
    let path = directory.path().join("source.ppt");
    std::fs::write(&path, bytes).expect("write PPT source");
    test(
        litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
            .expect("open positional PPT"),
    );
}

fn reopen(file: &File) -> File {
    eager(&file.to_bytes().expect("published bytes"))
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .text()
        .unwrap_or_else(|error| panic!("read {path}: {error}"))
        .unwrap_or_else(|| panic!("{path} has no text"))
        .into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap_or_else(|error| panic!("read {path} properties: {error}"))
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn paths(file: &File, query: &str) -> Vec<String> {
    file.query(query)
        .expect("query")
        .map(|node| node.expect("node").path().to_string())
        .collect()
}

#[test]
fn comments_read_like_pptx_comments() {
    let deck = eager(&fixture(WITH_COMMENTS));
    assert_eq!(
        prop(&deck, "/slide[1]/comment[1]", "author").as_deref(),
        Some("Administrator")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/comment[1]", "initials").as_deref(),
        Some("A")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/comment[1]", "index").as_deref(),
        Some("1")
    );
    assert!(
        prop(&deck, "/slide[1]/comment[1]", "date")
            .unwrap()
            .starts_with("2008-08-04T")
    );
    assert!(text(&deck, "/slide[1]/comment[1]").contains("This is a test comment"));
    assert_eq!(paths(&deck, "comment"), ["/slide[1]/comment[1]"]);
    assert_eq!(
        deck.get("/slide[1]/comment[2]").unwrap_err().code(),
        Code::PathNotFound
    );
}

#[test]
fn comment_add_set_and_remove_round_trip() {
    each_owner(&fixture(NO_COMMENTS), |source| {
        let before = source.to_bytes().expect("source bytes");
        let added = source
            .add(
                "/slide[2]",
                NewNode::wire("comment")
                    .prop(litchi_ops::Key::wire("text"), "Check this")
                    .prop(litchi_ops::Key::wire("author"), "Jane Doe")
                    .prop(litchi_ops::Key::wire("date"), "2026-10-17T09:30:00")
                    .prop(litchi_ops::Key::wire("x"), "1in")
                    .prop(litchi_ops::Key::wire("y"), "2in"),
            )
            .expect("add comment");
        assert_eq!(added.path.to_string(), "/slide[2]/comment[1]");
        let read = reopen(&added.file);
        assert_eq!(text(&read, "/slide[2]/comment[1]"), "Check this");
        assert_eq!(
            prop(&read, "/slide[2]/comment[1]", "initials").as_deref(),
            Some("JD")
        );
        assert_eq!(
            prop(&read, "/slide[2]/comment[1]", "date").as_deref(),
            Some("2026-10-17T09:30:00.000")
        );
        assert_eq!(
            prop(&read, "/slide[2]/comment[1]", "x").as_deref(),
            Some("2.54cm")
        );
        assert_eq!(source.to_bytes().unwrap(), before);

        let changed = read
            .set(
                "/slide[2]/comment[1]",
                props! { litchi_ops::Key::wire("text") => "Checked", litchi_ops::Key::wire("y") => "1in" },
            )
            .expect("set comment");
        let changed = reopen(&changed);
        assert_eq!(text(&changed, "/slide[2]/comment[1]"), "Checked");
        assert_eq!(
            prop(&changed, "/slide[2]/comment[1]", "y").as_deref(),
            Some("2.54cm")
        );
        assert_eq!(
            prop(&changed, "/slide[2]/comment[1]", "x").as_deref(),
            Some("2.54cm")
        );

        let removed = changed
            .remove("/slide[2]/comment[1]")
            .expect("remove comment");
        assert!(paths(&reopen(&removed), "comment").is_empty());
    });
}

#[test]
fn comment_noops_and_refusals_are_typed() {
    let source = eager(&fixture(WITH_COMMENTS));
    let before = source.to_bytes().unwrap();
    let current = text(&source, "/slide[1]/comment[1]");
    let noop = source
        .edit(|edit| {
            edit.set(
                "/slide[1]/comment[1]",
                props! { litchi_ops::Key::wire("text") => current.as_str() },
            )
        })
        .expect("equal text");
    assert!(noop.patch().is_noop());
    assert_eq!(noop.file().to_bytes().unwrap(), before);

    let missing_author = source
        .add(
            "/slide[1]",
            NewNode::wire("comment").prop(litchi_ops::Key::wire("text"), "x"),
        )
        .unwrap_err();
    assert_eq!(missing_author.code(), Code::MissingProperty);
    let bad_date = source
        .add(
            "/slide[1]",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("author"), "A")
                .prop(litchi_ops::Key::wire("date"), "yesterday"),
        )
        .unwrap_err();
    assert_eq!(bad_date.code(), Code::InvalidValue);
    let author_set = source
        .set(
            "/slide[1]/comment[1]",
            props! { litchi_ops::Key::wire("author") => "B" },
        )
        .unwrap_err();
    assert_eq!(author_set.code(), Code::UnsupportedProperty);
    assert!(
        source
            .add(
                "/slide[1]/shape[1]",
                NewNode::wire("comment").prop(litchi_ops::Key::wire("author"), "A")
            )
            .is_err()
    );
    assert_eq!(source.to_bytes().unwrap(), before);
}

const TABLES: &str = "poi/test-data/slideshow/bug61881.ppt";

/// A deck with a title and a 2x3 table authored by the native builder.
fn table_deck() -> Vec<u8> {
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 240, 40, "Title").unwrap();
    let mut table = litchi_ppt::writer::Table::new(2, 3).unwrap();
    for (row, texts) in [["A1", "B1", "C1"], ["A2", "B2", "C2"]].iter().enumerate() {
        for (column, text) in texts.iter().enumerate() {
            table.set_cell_text(row, column, *text).unwrap();
        }
    }
    writer.add_table(slide, 72, 120, table).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

#[test]
fn table_rows_cells_and_columns_read_like_pptx() {
    let deck = eager(&table_deck());
    assert_eq!(text(&deck, "/slide[1]/table[1]/tr[2]/tc[3]"), "C2");
    assert_eq!(text(&deck, "/slide[1]/table[1]/row[1]/cell[1]"), "A1");
    assert!(prop(&deck, "/slide[1]/table[1]/tr[1]", "height").is_some());
    assert!(prop(&deck, "/slide[1]/table[1]/col[2]", "width").is_some());
    assert_eq!(
        deck.get("/slide[1]/table[1]/tr[3]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(
        deck.get("/slide[1]/table[1]/col[4]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(
        paths(&deck, "/slide[1]/table[1] > tr"),
        ["/slide[1]/table[1]/tr[1]", "/slide[1]/table[1]/tr[2]"]
    );
    assert_eq!(paths(&deck, "tc").len(), 6);

    let powerpoint = eager(&fixture(TABLES));
    assert_eq!(paths(&powerpoint, "/slide[11]/table[1] > tr").len(), 5);
    assert_eq!(text(&powerpoint, "/slide[11]/table[1]/tr[1]/tc[1]"), "");
}

#[test]
fn reported_table_bands_round_trip_without_moving_child_anchors() {
    use litchi_ops::{Key, props::wire_entries};
    for (source, slide, expected) in [
        (table_deck(), 1, "100pt,100pt,100pt"),
        (fixture(TABLES), 11, "126pt"),
        (
            fixture("ole/ppt/table-gradient.ppt"),
            1,
            "86pt,96pt,106pt,116pt",
        ),
        (
            fixture("ole/ppt/table-options.ppt"),
            1,
            "86pt,96pt,106pt,116pt",
        ),
        (
            fixture("unified-ops/acceptance-fixtures/elements.ppt"),
            1,
            "100pt,100pt",
        ),
    ] {
        let table = format!("/slide[{slide}]/table[1]");
        each_owner(&source, |file| {
            let widths = (1..=expected.split(',').count())
                .map(|i| prop(&file, &format!("{table}/col[{i}]"), "width").unwrap())
                .collect::<Vec<_>>()
                .join(",");
            let set = |widths: &str| {
                file.edit(|e| e.set(table.as_str(), props! {Key::wire("colWidths")=>widths}))
                    .unwrap()
            };
            for edit in [set(&widths), set(expected)] {
                assert!(edit.patch().is_noop(), "{table} {widths}");
                assert_eq!(edit.file().to_bytes().unwrap(), source);
            }
        });
    }
    // The writer's group starts at (0,0) inside a nonzero slide anchor.
    let file = eager(&table_deck());
    let table = "/slide[1]/table[1]";
    let resize = |props: &[&str]| file.edit(|e| e.set(table, wire_entries(props))).unwrap();
    assert!(resize(&["rowHeight=40pt"]).patch().is_noop());
    let widths = "colWidths=1in,2in,1in";
    assert_eq!(
        resize(&[widths]).file().to_bytes().unwrap(),
        resize(&[widths, "rowHeight=40pt"])
            .file()
            .to_bytes()
            .unwrap()
    );
}

#[test]
fn scaled_powerpoint_table_keeps_its_grid_and_fill() {
    use litchi_ops::Key;
    let table = "/slide[11]/table[1]";
    let first = "/slide[11]/table[1]/tr[1]/tc[1]";
    let source = eager(&fixture(TABLES));
    let fill = prop(&source, first, "fill").unwrap();
    let add = source
        .add(table, NewNode::wire("col").prop(Key::wire("text"), "Added"))
        .unwrap();
    let wider = reopen(&add.file);
    assert_eq!(prop(&wider, first, "fill"), Some(fill.clone()));
    assert_eq!(
        prop(&wider, "/slide[11]/table[1]/tr[1]/tc[2]", "fill"),
        Some(fill)
    );
    assert_eq!(text(&wider, "/slide[11]/table[1]/tr[5]/tc[2]"), "Added");
    let smaller = reopen(&wider.remove("/slide[11]/table[1]/tr[1]").unwrap());
    assert_eq!(prop(&smaller, table, "rows").as_deref(), Some("4"));
    assert_eq!(text(&smaller, "/slide[11]/table[1]/tr[4]/tc[2]"), "Added");
}

#[test]
fn table_insertions_seed_cells_and_round_trip_at_each_position() {
    use litchi_ops::{Key, Placement};
    let table = "/slide[1]/table[1]";
    each_owner(&table_deck(), |source| {
        for (placement, at) in [
            (Placement::Start, 1),
            (Placement::after("/slide[1]/table[1]/tr[1]").unwrap(), 2),
            (Placement::End, 3),
        ] {
            let row = source
                .add(
                    table,
                    NewNode::wire("row")
                        .prop(Key::wire("height"), "0.5in")
                        .prop(Key::wire("cols"), 3)
                        .prop(Key::wire("c2"), "新")
                        .at(placement),
                )
                .unwrap();
            let path = format!("{table}/tr[{at}]");
            assert_eq!(row.path.to_string(), path);
            let read = reopen(&row.file);
            assert_eq!(text(&read, &format!("{path}/tc[2]")), "新");
            assert_eq!(prop(&read, &path, "height").as_deref(), Some("1.27cm"));
            let restored = reopen(&read.remove(path.as_str()).unwrap());
            assert_eq!(text(&restored, &format!("{table}/tr[2]/tc[2]")), "B2");
        }
        for at in [0, 1, 3] {
            let col = source
                .add(
                    table,
                    NewNode::wire("column")
                        .prop(Key::wire("width"), "1in")
                        .prop(Key::wire("text"), "all")
                        .at(Placement::Position(litchi_core::Position::new(at))),
                )
                .unwrap();
            let path = format!("{table}/col[{}]", at + 1);
            assert_eq!(col.path.to_string(), path);
            let read = reopen(&col.file);
            assert_eq!(prop(&read, &path, "width").as_deref(), Some("2.54cm"));
            for row in 1..=2 {
                assert_eq!(
                    text(&read, &format!("{table}/tr[{row}]/tc[{}]", at + 1)),
                    "all"
                );
            }
            let restored = reopen(&read.remove(path.as_str()).unwrap());
            assert_eq!(text(&restored, &format!("{table}/tr[2]/tc[3]")), "C2");
        }
        assert!(
            source
                .add(table, NewNode::wire("tr").prop(Key::wire("cols"), 2))
                .is_err()
        );
    });
}

#[test]
fn table_cell_text_and_grid_changes_round_trip() {
    each_owner(&table_deck(), |source| {
        let before = source.to_bytes().unwrap();
        let changed = source
            .set(
                "/slide[1]/table[1]/tr[1]/tc[2]",
                props! { litchi_ops::Key::wire("text") => "A longer cell text" },
            )
            .expect("cell text");
        let read = reopen(&changed);
        assert_eq!(
            text(&read, "/slide[1]/table[1]/tr[1]/tc[2]"),
            "A longer cell text"
        );
        assert_eq!(text(&read, "/slide[1]/table[1]/tr[1]/tc[1]"), "A1");
        assert_eq!(text(&read, "/slide[1]/table[1]/tr[2]/tc[2]"), "B2");
        assert_eq!(text(&read, "/slide[1]/shape[1]"), "Title");
        assert_eq!(source.to_bytes().unwrap(), before);

        let noop = source
            .edit(|edit| {
                edit.set(
                    "/slide[1]/table[1]/tr[2]/tc[1]",
                    props! { litchi_ops::Key::wire("text") => "A2" },
                )
            })
            .unwrap();
        assert!(noop.patch().is_noop());

        let table = "/slide[1]/table[1]";
        let row = source.add(table, NewNode::wire("row")).unwrap();
        assert_eq!(row.path.to_string(), "/slide[1]/table[1]/tr[3]");
        let col = reopen(&row.file)
            .add(
                table,
                NewNode::wire("column").at(litchi_ops::Placement::Start),
            )
            .unwrap();
        assert_eq!(col.path.to_string(), "/slide[1]/table[1]/col[1]");
        let wider = reopen(&col.file);
        assert_eq!(text(&wider, "/slide[1]/table[1]/tr[2]/tc[3]"), "B2");
        let first = "/slide[1]/table[1]/tr[1]/tc[1]";
        let spans = ["rowspan=2"];
        let merged = wider.set(first, props::wire_entries(&spans[..])).unwrap();
        assert_eq!(
            prop(&reopen(&merged), first, "rowspan").as_deref(),
            Some("2")
        );
        assert!(
            merged
                .set(first, props::wire_entries(&spans[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == merged.to_bytes().unwrap()
        );
        let narrower = wider.remove("/slide[1]/table[1]/col[1]").unwrap();
        let smaller = reopen(&narrower)
            .remove("/slide[1]/table[1]/tr[1]")
            .unwrap();
        assert_eq!(text(&reopen(&smaller), first), "A2");
        assert_eq!(prop(&smaller, table, "columns").as_deref(), Some("3"));
        assert_eq!(prop(&smaller, table, "rows").as_deref(), Some("2"));
        for fields in [
            &["colspan=2"][..],
            &["rowspan=0"],
            &["colspan=2", "text=lost"],
        ] {
            assert!(source.set(first, props::wire_entries(fields)).is_err());
        }
        assert!(
            source
                .add(
                    table,
                    NewNode::wire("tr").prop(litchi_ops::Key::wire("c4"), "outside")
                )
                .is_err()
        );
        assert!(source.to_bytes().unwrap() == before);
    });

    // PowerPoint-authored empty cells gain their first text atom.
    let powerpoint = eager(&fixture(TABLES));
    let changed = powerpoint
        .set(
            "/slide[11]/table[1]/tr[2]/tc[1]",
            props! { litchi_ops::Key::wire("text") => "filled" },
        )
        .unwrap();
    assert_eq!(
        text(&reopen(&changed), "/slide[11]/table[1]/tr[2]/tc[1]"),
        "filled"
    );
}

const SAMPLE: &str = "ole/ppt/SampleShow.ppt";

#[test]
fn shape_hyperlinks_add_set_and_remove_like_pptx() {
    each_owner(&fixture(SAMPLE), |source| {
        let before = source.to_bytes().unwrap();
        assert_eq!(
            source
                .get("/slide[1]/shape[1]/hyperlink")
                .unwrap_err()
                .code(),
            Code::PathNotFound
        );
        let added = source
            .add(
                "/slide[1]/shape[1]",
                NewNode::wire("hyperlink")
                    .prop(litchi_ops::Key::wire("url"), "https://example.com/")
                    .prop(litchi_ops::Key::wire("tooltip"), "Example"),
            )
            .expect("add hyperlink");
        assert_eq!(added.path.to_string(), "/slide[1]/shape[1]/hyperlink");
        let read = reopen(&added.file);
        let link = "/slide[1]/shape[1]/hyperlink";
        assert_eq!(
            prop(&read, link, "link").as_deref(),
            Some("https://example.com/")
        );
        assert_eq!(prop(&read, link, "tooltip").as_deref(), Some("Example"));
        assert_eq!(paths(&read, "hyperlink"), [link]);
        assert_eq!(source.to_bytes().unwrap(), before);

        // A tooltip-only set keeps the target; a slide jump; a named action.
        let tip = reopen(
            &read
                .set(link, props! { litchi_ops::Key::wire("tooltip") => "Other" })
                .unwrap(),
        );
        assert_eq!(
            prop(&tip, link, "link").as_deref(),
            Some("https://example.com/")
        );
        assert_eq!(prop(&tip, link, "tooltip").as_deref(), Some("Other"));
        let jump = reopen(
            &tip.set(link, props! { litchi_ops::Key::wire("link") => "slide[2]" })
                .unwrap(),
        );
        assert_eq!(prop(&jump, link, "link").as_deref(), Some("slide[2]"));
        let named = reopen(
            &jump
                .add(
                    "/slide[2]/shape[1]",
                    NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("link"), "NextSlide"),
                )
                .unwrap()
                .file,
        );
        assert_eq!(
            prop(&named, "/slide[2]/shape[1]/hyperlink", "link").as_deref(),
            Some("nextslide")
        );
        let cleared = reopen(
            &named
                .set(link, props! { litchi_ops::Key::wire("link") => "none" })
                .unwrap(),
        );
        assert_eq!(cleared.get(link).unwrap_err().code(), Code::PathNotFound);
        let removed = reopen(&named.remove("/slide[2]/shape[1]/hyperlink").unwrap());
        assert_eq!(
            removed
                .get("/slide[2]/shape[1]/hyperlink")
                .unwrap_err()
                .code(),
            Code::PathNotFound
        );
        assert_eq!(prop(&removed, link, "link").as_deref(), Some("slide[2]"));
    });
}

#[test]
fn hyperlink_refusals_are_typed() {
    let source = eager(&fixture(SAMPLE));
    let refused =
        |node: NewNode<'static>| source.add("/slide[1]/shape[1]", node).unwrap_err().code();
    assert_eq!(
        refused(
            NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("link"), "javascript:alert(1)")
        ),
        Code::InvalidValue
    );
    assert_eq!(refused(NewNode::wire("hyperlink")), Code::MissingProperty);
    assert_eq!(
        refused(NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("link"), "slide[9]")),
        Code::OutOfRange
    );
    assert_eq!(
        source
            .add(
                "/slide[1]",
                NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("link"), "https://a/")
            )
            .unwrap_err()
            .code(),
        Code::UnsupportedType
    );
}

/// A deck with one text box of two paragraphs and a line break.
fn text_deck() -> Vec<u8> {
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(
            slide,
            10,
            10,
            400,
            60,
            "Hello brave\u{b}new world\rSecond line",
        )
        .unwrap();
    writer.add_slide().unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

#[test]
fn runs_and_line_breaks_read_like_pptx() {
    let deck = eager(&text_deck());
    let paragraph = "/slide[1]/shape[1]/paragraph[1]";
    assert_eq!(text(&deck, &format!("{paragraph}/run[1]")), "Hello brave");
    assert_eq!(text(&deck, &format!("{paragraph}/run[2]")), "new world");
    assert!(deck.get(&format!("{paragraph}/linebreak[1]")).is_ok());
    assert_eq!(
        deck.get(&format!("{paragraph}/linebreak[2]"))
            .unwrap_err()
            .code(),
        Code::PathNotFound
    );
    assert_eq!(
        text(&deck, "/slide[1]/shape[1]/paragraph[2]/run[1]"),
        "Second line"
    );
    assert_eq!(
        paths(&deck, &format!("{paragraph} > run")),
        [format!("{paragraph}/run[1]"), format!("{paragraph}/run[2]")]
    );

    let sample = eager(&fixture(SAMPLE));
    let italic = "/slide[1]/shape[@name=Another Subtitle]/paragraph[3]/run[1]";
    assert_eq!(text(&sample, italic), "This bit is in italic green");
    assert_eq!(prop(&sample, italic, "italic").as_deref(), Some("true"));
}

#[test]
fn run_formatting_and_text_set_round_trip() {
    each_owner(&text_deck(), |source| {
        let before = source.to_bytes().unwrap();
        let run = "/slide[1]/shape[1]/paragraph[1]/run[2]";
        let changed = source
            .set(
                run,
                props! { litchi_ops::Key::wire("bold") => true, litchi_ops::Key::wire("size") => "28pt", litchi_ops::Key::wire("color") => "1F4E79", litchi_ops::Key::wire("underline") => "single" },
            )
            .expect("run format");
        let read = reopen(&changed);
        assert_eq!(text(&read, run), "new world");
        assert_eq!(prop(&read, run, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&read, run, "size").as_deref(), Some("28pt"));
        assert_eq!(prop(&read, run, "color").as_deref(), Some("#1F4E79"));
        assert_eq!(prop(&read, run, "underline").as_deref(), Some("single"));
        assert_eq!(
            prop(&read, "/slide[1]/shape[1]/paragraph[1]/run[1]", "bold"),
            None
        );
        assert_eq!(source.to_bytes().unwrap(), before);

        // The same text length keeps every run, and so does a changed length:
        // the edited run keeps its formatting and every other run its text
        // and formatting, through a save and reopen.
        let same = reopen(
            &read
                .set(run, props! { litchi_ops::Key::wire("text") => "NEW WORLD" })
                .unwrap(),
        );
        assert_eq!(text(&same, run), "NEW WORLD");
        assert_eq!(prop(&same, run, "bold").as_deref(), Some("true"));
        let longer = reopen(&reopen(
            &read
                .set(
                    run,
                    props! { litchi_ops::Key::wire("text") => "much longer text" },
                )
                .unwrap(),
        ));
        assert_eq!(text(&longer, run), "much longer text");
        for key in ["bold", "size", "color", "underline"] {
            assert_eq!(prop(&longer, run, key), prop(&read, run, key), "{key}");
        }
        for other in [
            "/slide[1]/shape[1]/paragraph[1]/run[1]",
            "/slide[1]/shape[1]/paragraph[2]",
            "/slide[1]/shape[1]/paragraph[2]/run[1]",
        ] {
            assert_eq!(text(&longer, other), text(&read, other), "{other}");
            for key in ["bold", "size", "color", "underline"] {
                assert_eq!(
                    prop(&longer, other, key),
                    prop(&read, other, key),
                    "{other} {key}"
                );
            }
        }

        // A run hyperlink.
        let linked = source
            .add(
                "/slide[1]/shape[1]/paragraph[2]/run[1]",
                NewNode::wire("hyperlink")
                    .prop(litchi_ops::Key::wire("link"), "https://example.com/run"),
            )
            .expect("run hyperlink");
        assert_eq!(
            linked.path.to_string(),
            "/slide[1]/shape[1]/paragraph[2]/run[1]/hyperlink"
        );
        let linked = reopen(&linked.file);
        assert_eq!(
            prop(
                &linked,
                "/slide[1]/shape[1]/paragraph[2]/run[1]/hyperlink",
                "link"
            )
            .as_deref(),
            Some("https://example.com/run")
        );
        let removed = reopen(
            &linked
                .remove("/slide[1]/shape[1]/paragraph[2]/run[1]/hyperlink")
                .unwrap(),
        );
        assert_eq!(
            removed
                .get("/slide[1]/shape[1]/paragraph[2]/run[1]/hyperlink")
                .unwrap_err()
                .code(),
            Code::PathNotFound
        );
    });
}

#[test]
fn a_text_change_clips_a_partial_run_hyperlink() {
    each_owner(&text_deck(), |source| {
        let linked = reopen(
            &source
                .add(
                    "/slide[1]/shape[1]/paragraph[2]/run[1]",
                    NewNode::wire("hyperlink")
                        .prop(litchi_ops::Key::wire("link"), "https://example.com/run"),
                )
                .expect("run hyperlink")
                .file,
        );
        // "world\rSe" -> "X" replaces the start of the linked "Second line".
        let changed = linked
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("text") => "Hello brave\u{b}new Xcond line" },
            )
            .unwrap();
        assert!(
            changed
                .tolerance_report()
                .unwrap()
                .repairs()
                .contains(&litchi_ppt::Defect::EditedTextRange.repair())
        );
        assert_eq!(
            text(&reopen(&changed), "/slide[1]/shape[1]"),
            "Hello brave\u{b}new Xcond line"
        );
        // A change beside the link keeps it.
        let kept = reopen(
            &linked
                .set(
                    "/slide[1]/shape[1]",
                    props! { litchi_ops::Key::wire("text") => "Hi\u{b}new world\rSecond line" },
                )
                .unwrap(),
        );
        assert_eq!(
            prop(
                &kept,
                "/slide[1]/shape[1]/paragraph[2]/run[1]/hyperlink",
                "link"
            )
            .as_deref(),
            Some("https://example.com/run")
        );
    });
}

#[test]
fn theme_reads_the_round_trip_theme_like_pptx() {
    let deck = eager(&fixture("poi/test-data/slideshow/headers_footers_2007.ppt"));
    assert_eq!(prop(&deck, "/theme", "name").as_deref(), Some("Office"));
    assert_eq!(prop(&deck, "/theme", "dk2").as_deref(), Some("#1F497D"));
    assert_eq!(
        prop(&deck, "/theme", "hyperlink").as_deref(),
        Some("#0000FF")
    );
    assert_eq!(
        prop(&deck, "/theme", "headingFont").as_deref(),
        Some("Calibri")
    );
    assert_eq!(paths(&deck, "theme"), ["/theme"]);
    assert_eq!(
        eager(&fixture(NO_COMMENTS))
            .get("/theme")
            .unwrap_err()
            .code(),
        Code::PathNotFound
    );
    assert!(
        deck.set(
            "/theme",
            props! { litchi_ops::Key::wire("dk1") => "FF0000" }
        )
        .is_err()
    );
}

/// A deck with a bar and a pie Microsoft Graph chart.
fn chart_deck() -> Vec<u8> {
    use litchi_ppt::builder::{Chart, ChartKind};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    for kind in [ChartKind::Bar, ChartKind::Pie] {
        let mut chart = Chart::new(kind);
        chart.set_title("Quarterly sales");
        chart.set_categories(["Q1", "Q2", "Q3", "Q4"]);
        chart
            .add_series(Some("2024"), vec![1.5, 2.5, 3.5, 4.5])
            .unwrap();
        writer.add_chart(slide, 50, 50, 400, 240, chart).unwrap();
    }
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

#[test]
fn embedded_graph_charts_read_like_pptx_charts() {
    let deck = eager(&chart_deck());
    assert_eq!(
        paths(&deck, "chart"),
        ["/slide[1]/chart[1]", "/slide[1]/chart[2]"]
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "chartType").as_deref(),
        Some("bar")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "title").as_deref(),
        Some("Quarterly sales")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[2]", "chartType").as_deref(),
        Some("pie")
    );
    assert!(prop(&deck, "/slide[1]/chart[1]", "width").is_some());
    assert_eq!(
        deck.get("/slide[1]/chart[3]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "seriesCount").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]/series[1]", "valueCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]/series[1]", "categoryCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        paths(&deck, "series"),
        [
            "/slide[1]/chart[1]/series[1]",
            "/slide[1]/chart[2]/series[1]"
        ]
    );
    assert!(
        prop(&deck, "/slide[1]/chart[1]", "progId")
            .unwrap()
            .starts_with("MSGraph")
    );
    assert!(
        deck.set(
            "/slide[1]/chart[1]/series[1]",
            props! {litchi_ops::Key::wire("name")=>"Sales"}
        )
        .is_err()
    );
}

#[test]
fn graph_data_and_settings_round_trip() {
    use litchi_ops::{BatchItem, props::wire_entries};
    let path = "/slide[1]/chart[1]";
    let series = "/slide[1]/chart[1]/series[1]";
    each_owner(&chart_deck(), |file| {
        assert_eq!(prop(&file, series, "name").as_deref(), Some("2024"));
        assert_eq!(
            prop(&file, path, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
        assert_eq!(
            prop(&file, series, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
        assert_eq!(
            prop(&file, series, "values").as_deref(),
            Some("1.5,2.5,3.5,4.5")
        );
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(
            props! {
                litchi_ops::Key::wire("title")=>"Profit Σ",
                litchi_ops::Key::wire("gapWidth")=>62,
                litchi_ops::Key::wire("overlap")=>-10,
                litchi_ops::Key::wire("varyColors")=>true
            }
            .into_iter()
            .collect(),
        );
        let edit = file.apply(&item).unwrap();
        assert!(edit.value().warnings[0].message().contains("preview"));
        let changed = reopen(edit.file());
        for (key, expected) in [
            ("title", "Profit Σ"),
            ("gapWidth", "62"),
            ("overlap", "-10"),
            ("varyColors", "true"),
        ] {
            assert_eq!(
                prop(&changed, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert_eq!(
            prop(&changed, "/slide[1]/chart[2]", "title").as_deref(),
            Some("Quarterly sales")
        );
        assert_eq!(
            prop(&changed, series, "values"),
            prop(&file, series, "values")
        );
        let same = changed.apply(&item).unwrap();
        assert!(!same.value().changed && same.value().warnings.is_empty());
        assert_eq!(same.file().to_bytes().unwrap(), changed.to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        for props in [
            &["title=New", "gapWidth=501"],
            &["gapWidth=501", "title=New"],
            &["title=A", "Title=B"],
            &["axisTitle=A", "vTitle=B"],
        ] {
            assert!(file.set(path, wire_entries(&props[..])).is_err());
        }
    });
}

#[test]
fn graph_with_preview_and_value_axis() {
    use litchi_ops::props::wire_entries;
    let file = eager(&fixture("poi/test-data/slideshow/bug61881.ppt"));
    let paths = paths(&file, "chart");
    assert_eq!(paths.len(), 1);
    let path = paths[0].as_str();
    assert_eq!(
        prop(&file, path, "axisTitle").as_deref(),
        Some("Number of Cases")
    );
    let mut props = [
        "axisMax=350",
        "axisMin=10",
        "majorUnit=20",
        "minorUnit=5",
        "axisOrientation=maxMin",
        "axisTitle=Cases",
        "gridlines=true",
        "minorGridlines=true",
    ];
    for _ in 0..2 {
        props.reverse();
        let changed = reopen(&file.set(path, wire_entries(&props[..])).unwrap());
        let storage = |f: &File| {
            litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap())
                .unwrap()
                .presentation()
                .unwrap()
                .ole_storage(52)
                .unwrap()
                .unwrap()
        };
        let (a, b) = (storage(&file), storage(&changed));
        assert_eq!(a.compression(), b.compression());
        let streams = |s: litchi_ppt::embedded::storage::Storage| {
            let mut ole = litchi_cfb::OleFile::open(
                std::io::Cursor::new(s.decompressed_bytes(1 << 20).unwrap()),
                litchi_cfb::OleFileLimits::default(),
            )
            .unwrap();
            ["\u{1}CompObj", "\u{1}Ole", "\u{2}OlePres000"]
                .map(|name| ole.open_stream(&[name]).unwrap())
        };
        assert_eq!(streams(a), streams(b));
        for pair in props {
            let (key, expected) = pair.split_once('=').unwrap();
            assert_eq!(
                prop(&changed, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
    }
}

#[test]
fn chart_storage_requires_exclusive_ownership() {
    use litchi_ops::props::wire_entries;
    let mut bytes = chart_deck();
    // Make the second frame point to the first chart.
    let original = eager(&bytes);
    let ids = paths(&original, "chart")
        .iter()
        .map(|path| {
            prop(&original, path, "objectId")
                .unwrap()
                .parse::<u32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    let mut reference = [0, 0, 0xc1, 0x0b, 4, 0, 0, 0, 0, 0, 0, 0];
    reference[8..].copy_from_slice(&ids[1].to_le_bytes());
    let at = bytes.windows(12).position(|w| w == reference).unwrap();
    bytes[at + 8..at + 12].copy_from_slice(&ids[0].to_le_bytes());
    for file in [
        eager(&bytes),
        eager(&fixture(
            "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
        )),
    ] {
        let path = paths(&file, "chart").remove(0);
        assert_eq!(
            file.set(path.as_str(), wire_entries(&["title=Test"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
    }
}

#[test]
fn ole_and_media_frames_read_their_object_kinds() {
    let ole = eager(&fixture("poi/test-data/slideshow/testPPT_oleWorkbook.ppt"));
    let frame = "/slide[2]/ole[1]";
    assert!(
        prop(&ole, frame, "progId").is_some_and(|program| program.starts_with("Excel.Sheet")),
        "{:?}",
        prop(&ole, frame, "progId")
    );
    assert_eq!(prop(&ole, frame, "linked").as_deref(), Some("false"));
    assert!(prop(&ole, frame, "width").is_some());
    assert_eq!(paths(&ole, "ole"), [frame]);

    let sound = eager(&fixture("poi/test-data/slideshow/sound.ppt"));
    assert_eq!(paths(&sound, "audio"), ["/slide[1]/audio[1]"]);
    assert_eq!(paths(&sound, "media"), ["/slide[1]/media[1]"]);
    assert!(paths(&sound, "video").is_empty());
    assert!(
        sound
            .add(
                "/slide[1]",
                NewNode::wire("audio").prop(litchi_ops::Key::wire("src"), "a.wav")
            )
            .is_err()
    );
}

#[test]
fn native_frames_keep_content_when_their_anchor_changes() {
    use litchi_ops::props::wire_entries;
    for (bytes, path) in [
        (table_deck(), "/slide[1]/table[1]"),
        (chart_deck(), "/slide[1]/chart[1]"),
    ] {
        each_owner(&bytes, |file| {
            let before = file.to_bytes().unwrap();
            let edited = file
                .set(
                    path,
                    wire_entries(&["x=2in", "y=1in", "width=3in", "height=2in"][..]),
                )
                .unwrap();
            for owner in [&edited, &reopen(&edited)] {
                for (key, expected) in [
                    ("x", "5.08cm"),
                    ("y", "2.54cm"),
                    ("width", "7.62cm"),
                    ("height", "5.08cm"),
                ] {
                    assert_eq!(
                        prop(owner, path, key).as_deref(),
                        Some(expected),
                        "{path} {key}"
                    );
                }
            }
            assert!(file.set(path, wire_entries(&["width=-1in"][..])).is_err());
            assert_eq!(file.to_bytes().unwrap(), before);
        });
    }
}

#[test]
fn slide_advance_and_transition_share_the_native_timing_record() {
    use litchi_ops::props::wire_entries;
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .set_slide_timing(slide, litchi_ppt::writer::SlideTiming::default())
        .unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    each_owner(&output.into_inner(), |file| {
        let f = file
            .set(
                "/slide[1]",
                wire_entries(&["advanceTime=3250", "advanceClick=false", "transition=wipe"][..]),
            )
            .unwrap();
        let f = reopen(&f);
        for (key, want) in [
            ("advanceTime", "3250"),
            ("advanceClick", "false"),
            ("transition", "wipe"),
        ] {
            assert_eq!(prop(&f, "/slide[1]", key).as_deref(), Some(want));
        }
        assert_eq!(
            f.set(
                "/slide[1]",
                wire_entries(&["advanceClick=true", "advanceTime=86400001"][..])
            )
            .unwrap_err()
            .code(),
            Code::InvalidValue
        );
        assert_eq!(
            prop(&f, "/slide[1]", "advanceClick").as_deref(),
            Some("false")
        );
    });
}

#[test]
fn a_level_connector_can_be_moved_without_changing_its_height() {
    use litchi_ops::props::wire_entries;
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_connector(slide, 10, 20, 110, 20).unwrap();
    let mut out = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut out).unwrap();
    each_owner(&out.into_inner(), |file| {
        let path = "/slide[1]/connector[1]";
        let f = reopen(
            &file
                .set(path, wire_entries(&["x=1in", "y=2in"][..]))
                .unwrap(),
        );
        for (key, want) in [("x", "2.54cm"), ("y", "5.08cm"), ("height", "0cm")] {
            assert_eq!(prop(&f, path, key).as_deref(), Some(want));
        }
    });
}

#[test]
fn binary_body_formatting_covers_the_selected_text_and_keeps_the_owner() {
    use litchi_ops::props::wire_entries;
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 240, 40, "First\rSecond")
        .unwrap();
    let mut out = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut out).unwrap();
    each_owner(&out.into_inner(), |file| {
        let shape = "/slide[1]/shape[1]";
        let first = "/slide[1]/shape[1]/paragraph[1]";
        let second = "/slide[1]/shape[1]/paragraph[2]";
        let f = file
            .edit(|tx| {
                tx.set(
                    shape,
                    wire_entries(&["bold=true", "size=21pt", "color=336699", "x=1in"][..]),
                )?;
                tx.set(
                    second,
                    wire_entries(&["italic=true", "underline=single", "color=AA4400"][..]),
                )?;
                Ok(())
            })
            .unwrap()
            .into_file();
        let f = reopen(&f);
        for (path, key, value) in [
            (shape, "bold", "true"),
            (first, "color", "#336699"),
            (second, "italic", "true"),
            (second, "underline", "single"),
            (second, "color", "#AA4400"),
            (first, "size", "21pt"),
            (shape, "x", "2.54cm"),
        ] {
            assert_eq!(prop(&f, path, key).as_deref(), Some(value), "{path}.{key}");
        }
        assert_eq!(prop(&file, shape, "bold"), None);
        assert_eq!(
            f.set(second, wire_entries(&["bold=false", "size=13.5pt"][..]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        let before = f.to_bytes().unwrap();
        assert_eq!(
            f.set(shape, wire_entries(&["text=Replaced", "bold=true"][..]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        assert_eq!(f.to_bytes().unwrap(), before);
    });
}

#[test]
fn direct_shape_properties_round_trip_and_refuse_ambiguous_edits() {
    use litchi_ops::Key;
    let path = "/slide[1]/shape[1]";
    each_owner(&table_deck(), |file| {
        let original = file.to_bytes().unwrap();
        let appearance = || {
            props! {
                Key::wire("name")=>"Quarter 📊",
                Key::wire("alt")=>"Revenue by region",
                Key::wire("fill")=>"#123456",
                Key::wire("line")=>"#ABCDEF",
                Key::wire("lineWidth")=>"2pt",
                Key::wire("lineDash")=>"dash",
                Key::wire("lineJoin")=>"round",
                Key::wire("rotation")=>15,
                Key::wire("opacity")=>75,
                Key::wire("wrap")=>true,
                Key::wire("valign")=>"middle"
            }
        };
        let edited = reopen(&file.set(path, appearance()).unwrap());
        for (key, want) in [
            ("name", "Quarter 📊"),
            ("alt", "Revenue by region"),
            ("fill", "#123456"),
            ("line", "#ABCDEF"),
            ("lineDash", "dash"),
            ("lineJoin", "round"),
            ("rotation", "15"),
            ("opacity", "75%"),
            ("wrap", "true"),
            ("valign", "center"),
        ] {
            assert_eq!(prop(&edited, path, key).as_deref(), Some(want), "{key}");
        }
        assert_eq!(text(&edited, path), "Title");
        assert_eq!(
            edited.set(path, appearance()).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
        let err = file
            .set(
                path,
                props! {Key::wire("fill")=>"334455",Key::wire("name")=>"bad\0name"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert!(file.set(path, props! {Key::wire("opacity")=>101}).is_err());
        assert_eq!(file.to_bytes().unwrap(), original);
    });
}

#[test]
fn row_updates_and_table_cell_styles_are_atomic() {
    use litchi_ops::Key;
    let row = "/slide[1]/table[1]/tr[2]";
    let cell = "/slide[1]/table[1]/tr[2]/tc[1]";
    each_owner(&table_deck(), |file| {
        let before = file.to_bytes().unwrap();
        let values = || props! {Key::wire("c3")=>"East",Key::wire("c1")=>"West"};
        let style = || props! {Key::wire("fill")=>"AA7700",Key::wire("padding")=>"2pt",Key::wire("valign")=>"bottom",Key::wire("wrap")=>false};
        let edited = file
            .edit(|edit| {
                edit.set(row, values())?;
                edit.set(cell, style())
            })
            .unwrap();
        let edited = reopen(edited.file());
        assert_eq!(text(&edited, cell), "West");
        for (key, value) in [("c1", "West"), ("c2", "B2"), ("c3", "East")] {
            assert_eq!(prop(&edited, row, key).as_deref(), Some(value));
        }
        for (key, value) in [("fill", "#AA7700"), ("valign", "bottom"), ("wrap", "false")] {
            assert_eq!(prop(&edited, cell, key).as_deref(), Some(value));
        }
        assert_eq!(
            prop(&edited, cell, "padding"),
            prop(&edited, cell, "padding.left")
        );
        assert!(prop(&edited, cell, "padding").is_some());
        assert!(
            edited
                .edit(|edit| {
                    edit.set(row, values())?;
                    edit.set(cell, style())
                })
                .unwrap()
                .patch()
                .is_noop()
        );
        assert_eq!(
            file.set(
                row,
                props! {Key::wire("c1")=>"changed",Key::wire("c4")=>"absent"}
            )
            .unwrap_err()
            .code(),
            Code::UnsupportedCapability
        );
        assert!(
            file.set(
                cell,
                props! {Key::wire("padding")=>"1pt",Key::wire("padding.left")=>"2pt"}
            )
            .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), before);
    });
}

#[test]
fn paragraph_formats_keep_neighbors_and_support_cells_and_runs() {
    use litchi_ops::props::wire_entries;
    each_owner(&table_deck(), |file| {
        let shape = "/slide[1]/shape[1]";
        let first = "/slide[1]/shape[1]/paragraph[1]";
        let second = "/slide[1]/shape[1]/paragraph[2]";
        let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
        let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
        let file = file
            .set(
                shape,
                props! {litchi_ops::Key::wire("text")=>"First 📊\rSecond"},
            )
            .unwrap();
        let before = file.to_bytes().unwrap();
        let paragraph = [
            "align=center",
            "spaceBefore=6pt",
            "spaceAfter=3pt",
            "lineSpacing=120%",
            "direction=rtl",
            "level=2",
            "list=dash",
        ];
        let style = [
            "align=right",
            "bold=true",
            "italic=true",
            "size=18pt",
            "color=336699",
            "baseline=10",
            "fill=FFFF00",
        ];
        let change = |source: &File| {
            source
                .edit(|edit| {
                    edit.set(second, wire_entries(&paragraph[..]))?;
                    edit.set(cell, wire_entries(&style[..]))?;
                    edit.set(run, wire_entries(&["superscript=true"][..]))?;
                    Ok(())
                })
                .unwrap()
        };
        let edited = reopen(change(&file).file());
        for assignment in paragraph {
            let (key, want) = assignment.split_once('=').unwrap();
            assert_eq!(prop(&edited, second, key).as_deref(), Some(want), "{key}");
            assert_eq!(prop(&edited, first, key), prop(&file, first, key));
        }
        for (key, want) in [
            ("color", "#336699"),
            ("size", "18pt"),
            ("bold", "true"),
            ("fill", "#FFFF00"),
            ("align", "right"),
            ("baseline", "10%"),
        ] {
            assert_eq!(prop(&edited, cell, key).as_deref(), Some(want), "{key}");
        }
        assert_eq!(prop(&edited, run, "baseline").as_deref(), Some("30%"));
        assert_eq!(text(&edited, shape), text(&file, shape));
        assert!(change(&edited).patch().is_noop());
        for assignment in [
            "level=5",
            "spaceBefore=1.2pt",
            "list=numbered",
            "font=Missing Typeface",
        ] {
            assert!(
                file.set(second, wire_entries(&["bold=true", assignment][..]))
                    .is_err()
            );
        }
        assert_eq!(file.to_bytes().unwrap(), before);
    });
}

#[test]
fn presentation_photo_album_settings_round_trip() {
    use litchi_ops::props::wire_entries;
    each_owner(&fixture("ole/ppt/photo-album.ppt"), |file| {
        let before = file.to_bytes().unwrap();
        assert_eq!(
            prop(&file, "/", "photoAlbum.layout").as_deref(),
            Some("twoPicturesAndTitle")
        );
        let clear = || wire_entries(&["photoAlbum.enabled=false"][..]);
        let plain = reopen(&file.set("/", clear()).unwrap());
        assert_eq!(prop(&plain, "/", "photoAlbum.layout"), None);
        assert_eq!(
            plain.set("/", clear()).unwrap().to_bytes().unwrap(),
            plain.to_bytes().unwrap()
        );
        let settings = [
            "photoAlbum.layout=fourPictures",
            "photoAlbum.frameShape=roundedRectangle",
            "photoAlbum.useGrayscale=true",
            "photoAlbum.hasCaptions=true",
        ];
        let album = reopen(&plain.set("/", wire_entries(&settings[..])).unwrap());
        let updated = reopen(
            &album
                .set("/", wire_entries(&["photoAlbum.hasCaptions=false"][..]))
                .unwrap(),
        );
        for assignment in settings {
            let (key, want) = assignment.split_once('=').unwrap();
            assert_eq!(prop(&album, "/", key).as_deref(), Some(want));
            let want = if key == "photoAlbum.hasCaptions" {
                "false"
            } else {
                want
            };
            assert_eq!(prop(&updated, "/", key).as_deref(), Some(want));
        }
        for invalid in [
            "photoAlbum.layout=seven",
            "photoAlbum.frameShape=99",
            "photoAlbum.enabled=false",
        ] {
            assert!(
                file.set(
                    "/",
                    wire_entries(&["photoAlbum.hasCaptions=false", invalid][..])
                )
                .is_err()
            );
        }
        assert_eq!(file.to_bytes().unwrap(), before);
    });
}

#[test]
fn presentation_metadata_print_and_show_preferences_round_trip() {
    use litchi_ops::props::wire_entries;
    each_owner(&fixture("poi/test-data/slideshow/41246-1.ppt"), |file| {
        let before = file.to_bytes().unwrap();
        let settings = [
            "firstSlideNum=9",
            "direction=rtl",
            "print.what=notes",
            "print.colorMode=grayscale",
            "print.scaleToFitPaper=true",
            "print.frameSlides=true",
            "print.hiddenSlides=false",
            "show.loop=true",
            "show.animation=false",
            "show.narration=false",
            "show.useTimings=false",
        ];
        let metadata = [
            "title=Report",
            "subject=Results",
            "author=Analyst",
            "keywords=North, South",
            "description=Quarterly data",
            "category=Reports",
            "revisionNumber=12",
            "extended.company=New company",
            "extended.manager=Manager",
            "extended.application=Office",
            "extended.template=Plain",
            "lastModifiedBy=Editor",
            "created=2023-01-02T03:04:05Z",
            "modified=2023-02-03T04:05:06Z",
        ];
        let updated = file.set("/", wire_entries(&settings[..])).unwrap();
        let updated = reopen(&updated.set("/", wire_entries(&metadata[..])).unwrap());
        for assignment in settings.into_iter().chain(metadata) {
            let (key, want) = assignment.split_once('=').unwrap();
            assert_eq!(prop(&updated, "/", key).as_deref(), Some(want), "{key}");
        }
        assert_eq!(prop(&updated, "/", "rtl").as_deref(), Some("true"));
        for (short, long) in [
            ("clr", "color"),
            ("gray", "grayscale"),
            ("bw", "blackAndWhite"),
        ] {
            let colored = updated
                .set(
                    "/",
                    props! {litchi_ops::Key::wire("print.colorMode")=>short},
                )
                .unwrap();
            assert_eq!(
                prop(&reopen(&colored), "/", "print.colorMode").as_deref(),
                Some(long)
            );
        }
        for assignments in [&settings[..], &metadata[..]] {
            assert_eq!(
                updated
                    .set("/", wire_entries(assignments))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                updated.to_bytes().unwrap()
            );
        }
        for assignments in [
            ["title=Discard", "rtl=false"],
            ["show.loop=true", "firstSlideNum=10000"],
            ["rtl=false", "direction=rtl"],
        ] {
            assert!(file.set("/", wire_entries(&assignments[..])).is_err());
        }
        assert_eq!(file.to_bytes().unwrap(), before);
    });
}

#[test]
fn click_properties_change_only_the_selected_owner() {
    use litchi_ops::props::wire_entries;
    for (bytes, path) in [
        (table_deck(), "/slide[1]/shape[1]"),
        (table_deck(), "/slide[1]/shape[1]/paragraph[1]/run[1]"),
        (fixture("ole/ppt/ppt_with_png.ppt"), "/slide[1]/picture[1]"),
        (
            fixture("microsoft-office/powerpoint/powerpoint-visual-objects.ppt"),
            "/slide[5]/group[1]",
        ),
    ] {
        each_owner(&bytes, |source| {
            let fields = ["link=https://example.com/", "tooltip=Report"];
            if path == "/slide[5]/group[1]" {
                let err = source.set(path, wire_entries(&fields[..])).unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert_eq!(source.to_bytes().unwrap(), bytes);
                return;
            }
            let f = reopen(&source.set(path, wire_entries(&fields[..])).unwrap());
            assert_eq!(
                prop(&f, path, "link").as_deref(),
                Some("https://example.com/")
            );
            assert_eq!(prop(&f, path, "tooltip").as_deref(), Some("Report"));
            assert_eq!(
                f.set(path, wire_entries(&fields[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                f.to_bytes().unwrap()
            );
            assert!(
                source
                    .set(path, wire_entries(&["link=none", "tooltip=Bad"][..]))
                    .is_err()
            );
            assert_eq!(source.to_bytes().unwrap(), bytes);
        });
    }
}

#[test]
fn picture_crop_round_trips_and_rejects_empty_and_overlapping_edges() {
    use litchi_ops::props::wire_entries;
    let source = eager(&fixture("ole/ppt/ppt_with_png.ppt"));
    let path = "/slide[1]/picture[1]";
    let change = ["crop=10,20,30,40", "name=Photo", "alt=East region"];
    let f = reopen(&source.set(path, wire_entries(&change[..])).unwrap());
    for (key, want) in [
        ("crop", "10.001,20,30,39.999"),
        ("name", "Photo"),
        ("alt", "East region"),
    ] {
        assert_eq!(prop(&f, path, key).as_deref(), Some(want));
    }
    for invalid in [
        &["cropLeft=80", "cropRight=20"][..],
        &["crop=1,2,3,4", "cropLeft=20"][..],
    ] {
        assert!(f.set(path, wire_entries(invalid)).is_err());
    }
    assert_eq!(
        f.set(path, wire_entries(&change[..]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        f.to_bytes().unwrap()
    );
}

#[test]
fn slide_properties_update_existing_notes_and_effect_speed() {
    use litchi_ops::props::wire_entries;
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .set_slide_timing(slide, litchi_ppt::writer::SlideTiming::default())
        .unwrap();
    writer.set_slide_notes(slide, "Before").unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    each_owner(&output.into_inner(), |source| {
        let fields = ["notes=New notes", "transition=wipe", "transitionSpeed=fast"];
        let f = reopen(&source.set("/slide[1]", wire_entries(&fields[..])).unwrap());
        assert_eq!(text(&f, "/slide[1]/notes"), "New notes");
        assert_eq!(prop(&f, "/slide[1]", "notes").as_deref(), Some("New notes"));
        assert_eq!(
            prop(&f, "/slide[1]", "transitionSpeed").as_deref(),
            Some("fast")
        );
        assert_eq!(
            f.set("/slide[1]", wire_entries(&fields[..]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
        assert!(
            source
                .set(
                    "/slide[1]",
                    wire_entries(&["notes=Discard", "transitionSpeed=fast", "transition=none"][..])
                )
                .is_err()
        );
        assert_eq!(text(&source, "/slide[1]/notes"), "Before");
    });
}

#[test]
fn preset_geometry_and_connector_strokes_preserve_the_other_shape() {
    use litchi_ops::props::wire_entries;
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_rectangle(slide, 20, 20, 200, 180).unwrap();
    writer.add_connector(slide, 30, 40, 120, 130).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    each_owner(&output.into_inner(), |source| {
        let shape = "/slide[1]/shape[1]";
        let connector = "/slide[1]/connector[1]";
        let changes = [
            "geometry=ellipse",
            "fill=none",
            "hidden=true",
            "line=001122",
            "lineCap=flat",
            "cmpd=dbl",
            "lineOpacity=50",
        ];
        let stroke = [
            "headEnd=oval",
            "tailEnd=triangle",
            "lineWidth=2pt",
            "lineJoin=round",
            "color=889900",
            "lineDash=lgDash",
            "flipH=true",
        ];
        let edited = source.set(shape, wire_entries(&changes[..])).unwrap();
        let edited = reopen(&edited.set(connector, wire_entries(&stroke[..])).unwrap());
        for (path, fields) in [(shape, &changes[..]), (connector, &stroke[..])] {
            for value in fields {
                let (key, want) = value.split_once('=').unwrap();
                let got = prop(&edited, path, key).unwrap_or_else(|| panic!("{path} {key}"));
                if key != "lineWidth" {
                    assert_eq!(got.trim_start_matches('#'), want, "{key}");
                }
            }
            assert_eq!(
                edited
                    .set(path, wire_entries(fields))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                edited.to_bytes().unwrap()
            );
        }
        assert!(
            source
                .set(shape, wire_entries(&["geometry=custom", "fill=123456"][..]))
                .is_err()
        );
        assert_eq!(prop(&source, shape, "geometry").as_deref(), Some("rect"));
    });
}

#[test]
fn inserting_an_outline_style_preserves_later_slide_references() {
    use litchi_ops::props::wire_entries;
    let source = eager(&fixture("poi/test-data/slideshow/basic_test_ppt_file.ppt"));
    let path = "/slide[1]/shape[1]";
    let later = "/slide[2]/shape[1]";
    let change = ["align=right", "spaceAfter=6pt"];
    let edited = reopen(&source.set(path, wire_entries(&change[..])).unwrap());
    assert_eq!(prop(&edited, path, "align").as_deref(), Some("right"));
    assert_eq!(text(&edited, later), text(&source, later));
    assert_eq!(
        prop(&edited, "/slide[2]", "slideNumber"),
        prop(&source, "/slide[2]", "slideNumber")
    );
    assert_eq!(
        edited
            .set(path, wire_entries(&change[..]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        edited.to_bytes().unwrap()
    );
}

#[test]
fn slide_animation_records_keep_legacy_effects_timing_and_builds_distinct() {
    each_owner(
        &fixture("microsoft-office/powerpoint/powerpoint-master-motion.ppt"),
        |file| {
            let list = paths(&file, "animation");
            assert_eq!(
                list,
                [
                    "/slide[2]/animation[1]",
                    "/slide[2]/animation[2]",
                    "/slide[2]/animation[3]"
                ]
            );
            assert_eq!(
                prop(&file, &list[0], "recordKind").as_deref(),
                Some("legacy")
            );
            assert_eq!(prop(&file, &list[1], "class").as_deref(), Some("entr"));
            assert_eq!(prop(&file, &list[1], "presetId").as_deref(), Some("2"));
            assert_eq!(
                prop(&file, &list[2], "recordKind").as_deref(),
                Some("paragraphBuild")
            );
            assert_eq!(
                prop(&file, &list[1], "shapeId"),
                prop(&file, &list[2], "shapeId")
            );
            assert_eq!(
                prop(&file, &list[1], "buildId"),
                prop(&file, &list[2], "buildId")
            );
            assert!(
                file.set(
                    list[1].as_str(),
                    props! {litchi_ops::Key::wire("delay")=>500i64}
                )
                .is_err()
            );
        },
    );
}

#[test]
fn rotated_table_edits_are_refused_without_changing_the_deck() {
    let mut data = fixture("ole/ppt/table-options.ppt");
    // Replace the group's explicit zero rotation with 90 degrees (16.16).
    let opt = [0x13, 0, 0x0b, 0xf0, 6, 0, 0, 0, 4, 0, 0, 0, 0, 0];
    let offset = data.windows(opt.len()).position(|w| w == opt).unwrap();
    data[offset + 10..offset + 14].copy_from_slice(&(90i32 << 16).to_le_bytes());
    each_owner(&data, |source| {
        let table = "/slide[1]/table[1]";
        for kind in ["tr", "col"] {
            let err = source.add(table, NewNode::wire(kind)).err().unwrap();
            assert_eq!(err.code(), Code::UnsupportedCapability);
        }
        assert_eq!(source.to_bytes().unwrap(), data);
    });
}

#[test]
fn rotated_table_cells_are_refused_unless_turned_by_whole_turns() {
    let source = fixture("ole/ppt/table-options.ppt");
    let table = "/slide[1]/table[1]";
    // Replace each cell's fill flags with a rotation (16.16 degrees).
    let flags = [0xbf, 1, 0x18, 0, 0x18, 0];
    for degrees in [90_i32, -90, 360, -360, 720] {
        let mut data = source.clone();
        let mut at = 0;
        while let Some(found) = data[at..].windows(6).position(|w| w == flags) {
            data[at + found..at + found + 2].copy_from_slice(&[4, 0]);
            data[at + found + 2..at + found + 6].copy_from_slice(&(degrees << 16).to_le_bytes());
            at += found + 6;
        }
        assert!(at > 0);
        each_owner(&data, |source| {
            let added = source.add(table, NewNode::wire("tr"));
            let removed = source.remove("/slide[1]/table[1]/tr[1]");
            if degrees % 360 == 0 {
                assert!(added.is_ok() && removed.is_ok(), "{degrees}");
            } else {
                for err in [added.err().unwrap(), removed.err().unwrap()] {
                    assert_eq!(err.code(), Code::UnsupportedCapability);
                }
                let err = source.add(table, NewNode::wire("col")).err().unwrap();
                assert_eq!(err.code(), Code::UnsupportedCapability);
                assert_eq!(source.to_bytes().unwrap(), data);
            }
        });
    }
}

#[test]
fn cell_borders_only_change_the_selected_line() {
    use litchi_ops::props::wire_entries;
    use litchi_ppt::writer::table::{CellBorder, CellBorderSide};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut table = litchi_ppt::writer::Table::new(2, 2).unwrap();
    for row in 0..2 {
        table.set_cell_text(row, 0, "Label").unwrap();
        table
            .set_cell_border(
                row,
                0,
                CellBorderSide::Left,
                CellBorder {
                    color: 0x123456,
                    width_pt: 1,
                },
            )
            .unwrap();
    }
    writer.add_table(slide, 30, 20, table).unwrap();
    let source = writer.build().unwrap().to_bytes().unwrap();
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    let line_data = |file: &File| {
        let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = pkg.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        drawing.shapes()[0]
            .children()
            .iter()
            .map(|s| s.container().record().data().to_vec())
            .collect::<Vec<_>>()
    };
    each_owner(&source, |file| {
        let before = line_data(&file);
        let edits = ["border.left=2pt dash #123456"];
        let commit = file
            .edit(|edit| edit.set(cell, wire_entries(&edits[..])))
            .unwrap();
        let after = reopen(commit.file());
        let mut expected = before;
        let output = line_data(&after);
        assert_ne!(expected[1], output[1]);
        assert!(
            output[1]
                .windows(6)
                .any(|v| v == [0xc0, 1, 0x12, 0x34, 0x56, 0])
        );
        assert!(
            output[1]
                .windows(6)
                .any(|v| v == [0xcb, 1, 0x38, 0x63, 0, 0])
        );
        expected[1].clone_from(&output[1]);
        assert_eq!(expected, output);
        assert_eq!(
            after
                .set(cell, wire_entries(&edits[..]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            after.to_bytes().unwrap()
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
        let mixed = after
            .set(
                cell,
                wire_entries(
                    &[
                        "border.left=none",
                        "fill=#775533",
                        "bold=true",
                        "padding.top=1pt",
                        "valign=bottom",
                    ][..],
                ),
            )
            .unwrap();
        let mixed = reopen(&mixed);
        assert_eq!(prop(&mixed, cell, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&mixed, cell, "fill").as_deref(), Some("#775533"));
        assert_eq!(&line_data(&mixed)[2..], &output[2..]);
        for invalid in [
            &["border.right=none", "fill=#000000"][..],
            &["border.all=none"],
            &["border.left=none", "border.all=none"],
            &["border.left=-1pt"],
        ] {
            assert!(file.set(cell, wire_entries(invalid)).is_err());
        }
        assert_eq!(file.to_bytes().unwrap(), source);
    });
}

#[test]
fn table_dimensions_keep_bands_and_dividers_aligned() {
    use litchi_ops::props::wire_entries;
    let table = "/slide[1]/table[1]";
    let edits = [
        "colWidths=1in,2in,1in",
        "rowHeight=0.5in",
        "x=2in",
        "name=Results",
        "alt=Revenue",
    ];
    each_owner(&table_deck(), |file| {
        let before = file.to_bytes().unwrap();
        let limits = litchi_ops::transaction::SemanticLimits::builder()
            .max_expanded_targets(1)
            .unwrap()
            .build()
            .unwrap();
        let limited = file.edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.set(table, wire_entries(&edits[..])),
        );
        assert_eq!(limited.unwrap_err().code(), Code::LimitExceeded);
        let commit = file
            .edit(|edit| edit.set(table, wire_entries(&edits[..])))
            .unwrap();
        let changed = reopen(commit.file());
        for (path, key, value) in [
            (table, "width", "10.16cm"),
            (table, "height", "2.54cm"),
            (table, "alt", "Revenue"),
            ("/slide[1]/table[1]/col[3]", "width", "2.54cm"),
            ("/slide[1]/table[1]/tr[2]", "height", "1.27cm"),
        ] {
            assert_eq!(prop(&changed, path, key).as_deref(), Some(value));
        }
        assert_eq!(text(&changed, "/slide[1]/table[1]/tr[2]/tc[3]"), "C2");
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
        for invalid in [
            &["rowHeight=0pt"][..],
            &["colWidths=1in"],
            &["rowHeight=1in", "height=3in"],
            &["rowHeight=200in"],
        ] {
            assert!(file.set(table, wire_entries(invalid)).is_err());
        }
    });
    let file = eager(&fixture(TABLES));
    let table = "/slide[11]/table[1]";
    let cell = "/slide[11]/table[1]/tr[1]/tc[1]";
    assert_eq!(
        file.set(cell, wire_entries(&["border.left=none"][..]))
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    let edits = [
        "colWidths=2in",
        "rowHeight=0.5in",
        "border.left=2pt solid #AA2255",
        "border.top=single;4; #AA2255",
    ];
    let changed = reopen(&file.set(table, wire_entries(&edits[..])).unwrap());
    assert_eq!(prop(&changed, table, "height").as_deref(), Some("6.35cm"));
    assert_eq!(prop(&changed, table, "width").as_deref(), Some("5.08cm"));
    assert_eq!(
        changed
            .set(table, wire_entries(&edits[..]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        changed.to_bytes().unwrap()
    );
}

#[test]
fn table_borders_require_full_coverage_without_overlaps() {
    use litchi_ops::props::wire_entries;
    let table = "/slide[14]/table[1]";
    let source = eager(&fixture("poi/test-data/slideshow/42520.ppt"));
    // A narrow spacer column interrupts the horizontal rules.
    let edit = ["border.vertical=1pt dot 8899AA", "rowHeight=0.5in"];
    let changed = reopen(&source.set(table, wire_entries(&edit[..])).unwrap());
    assert_eq!(prop(&changed, table, "height").as_deref(), Some("10.16cm"));
    for key in ["border.horizontal", "border.all"] {
        let err = changed
            .set(table, props! { litchi_ops::Key::wire(key) => "none" })
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
    }
    let all = ["border.all=2pt solid 112233"];
    let table = "/slide[11]/table[1]";
    let changed = eager(&fixture(TABLES))
        .set(table, wire_entries(&all[..]))
        .unwrap();
    let inside = ["border.horizontal=2pt solid 112233"];
    assert!(
        changed
            .edit(|edit| edit.set(table, wire_entries(&inside[..])))
            .unwrap()
            .patch()
            .is_noop()
    );
}

#[test]
fn a_shared_line_cannot_override_a_neighbours_outline() {
    use litchi_ops::props::wire_entries;
    use litchi_ppt::writer::table::{CellBorder, CellBorderSide::*};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut grid = litchi_ppt::writer::Table::new(1, 2).unwrap();
    let stroke = CellBorder {
        width_pt: 1,
        color: 0xff,
    };
    for side in [Left, Top, Right, Bottom] {
        grid.set_cell_border(0, 1, side, stroke).unwrap();
    }
    for side in [Left, Right] {
        grid.set_cell_border(0, 0, side, stroke).unwrap();
    }
    writer.add_table(slide, 20, 20, grid).unwrap();
    let file = eager(&writer.build().unwrap().to_bytes().unwrap());
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    let error = file
        .set(cell, wire_entries(&["border.right=none"][..]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("outline"), "{error}");
    file.set(cell, wire_entries(&["border.left=none"][..]))
        .unwrap();
    let error = file
        .set(cell, wire_entries(&["border.top=none"][..]))
        .unwrap_err();
    assert!(
        error
            .message()
            .contains("no separate line covers exactly this edge"),
        "{error}"
    );
    assert!(error.message().contains("border.horizontal"));
}
