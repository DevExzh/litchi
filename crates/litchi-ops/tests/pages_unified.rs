//! Unified Pages reads and writes: paragraphs (set, add,
//! remove, move, swap), anchored objects, body tables, headers and footers,
//! footnotes, section names, document properties, creation, package
//! directories and coalesced batches, over the leaf's focused transactions.

#![cfg(feature = "pages")]

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Capabilities, Verb};
use litchi_ops::{Code, ElementKind, File, NewNode, Placement, create, open, open_bytes, props};

fn fixture(path: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(path)
}

fn read(path: &str) -> File {
    open_bytes(std::fs::read(fixture(path)).expect("read fixture")).expect("open")
}

fn text(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .expect("path")
        .view()
        .text()
        .expect("text")
        .map(std::borrow::Cow::into_owned)
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("path");
    let format = node.view().format().expect("format");
    format
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().expect("publish")).expect("reopen")
}

fn zip_members(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("zip");
    (0..archive.len())
        .map(|index| {
            let mut entry = archive.by_index(index).expect("entry");
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).expect("entry bytes");
            (
                entry.name().expect("valid ZIP member name").into_owned(),
                bytes,
            )
        })
        .collect()
}

fn pages_comment_input() -> File {
    // The tracked Pages table fixture has the required table topology but no
    // root comment.  Author one through the leaf's semantic transaction so
    // the unified test exercises a populated, reply-free source; host-vs-leaf
    // differential coverage remains in the iWork parity cases.
    let source = std::fs::read(fixture("pages/body-table-cells-native.pages"))
        .expect("read Pages comment source");
    let package = litchi_pages::Package::from_bytes(&source).expect("open Pages source");
    let commit = package
        .edit_body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("select Pages comment cell")
        .set("D7 native Pages root")
        .expect("author Pages root")
        .commit()
        .expect("commit Pages root");
    let mut bytes = Vec::new();
    commit
        .package()
        .write_to(&mut bytes)
        .expect("serialize Pages comment source");
    open_bytes(bytes).expect("open authored Pages source")
}

fn paragraphs(file: &File) -> Vec<String> {
    file.query("p")
        .expect("query")
        .map(|node| {
            node.expect("node")
                .view()
                .text()
                .expect("text")
                .map(std::borrow::Cow::into_owned)
                .unwrap_or_default()
        })
        .collect()
}

#[test]
fn paragraphs_add_remove_move_and_swap() {
    let file = read("pages/basic.pages");
    assert_eq!(
        paragraphs(&file),
        [
            "Litchi native Pages fixture",
            "Buffa lazy-view migration verification",
            "2026-08-07"
        ]
    );
    let litchi_ops::Added {
        file: added, path, ..
    } = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(litchi_ops::Key::wire("text"), "Inserted second")
                .at(Placement::Position(litchi_core::Position::new(1))),
        )
        .expect("add");
    assert_eq!(path.to_string(), "/body/p[2]");
    assert_eq!(
        text(&reopen(&added), "/body/p[2]").as_deref(),
        Some("Inserted second")
    );
    let litchi_ops::Added {
        file: appended,
        path,
        ..
    } = added
        .add(
            "/body",
            NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "Last"),
        )
        .expect("append");
    assert_eq!(path.to_string(), "/body/p[5]");

    let removed = appended.remove("/body/p[1]").expect("remove");
    assert_eq!(
        paragraphs(&reopen(&removed)),
        [
            "Inserted second",
            "Buffa lazy-view migration verification",
            "2026-08-07",
            "Last"
        ]
    );
    let moved = removed
        .move_to("/body/p[4]", Placement::Start)
        .expect("move");
    assert_eq!(paragraphs(&moved)[0], "Last");
    let swapped = moved.swap("/body/p[1]", "/body/p[4]").expect("swap");
    let reopened = reopen(&swapped);
    assert_eq!(paragraphs(&reopened)[0], "2026-08-07");
    assert_eq!(paragraphs(&reopened)[3], "Last");
    // The source handle is untouched.
    assert_eq!(paragraphs(&file).len(), 3);
}

#[test]
fn paragraphs_move_across_sections() {
    let file = read("pages/body-sections-unicode.pages");
    let moved = file
        .move_to("/body/p[1]", Placement::End)
        .expect("move to the second section");
    let reopened = reopen(&moved);
    assert_eq!(
        paragraphs(&reopened),
        [
            "First section marker.",
            "Second section marker — end.",
            "Pages borrowed body 😀"
        ]
    );
    assert_eq!(
        prop(&reopened, "/body/p[3]", "section").as_deref(),
        Some("2")
    );
}

#[test]
fn anchored_objects_survive_paragraph_writes_and_go_with_their_paragraph() {
    let file = read("pages/body-table-read-native.pages");
    let anchored = file
        .query("p[objects>0]")
        .expect("query")
        .next()
        .expect("an anchored paragraph")
        .expect("node")
        .path()
        .to_string();
    let edited = file
        .set(
            &anchored,
            props! { litchi_ops::Key::wire("text") => "Caption" },
        )
        .expect("set keeps the table");
    let reopened = reopen(&edited);
    assert_eq!(text(&reopened, &anchored).as_deref(), Some("Caption"));
    assert_eq!(prop(&reopened, &anchored, "objects").as_deref(), Some("1"));
    assert_eq!(
        prop(&reopened, "/", "tableCount"),
        prop(&file, "/", "tableCount")
    );
    // A paragraph whose anchors are body tables goes with its tables.
    let tables: i64 = prop(&file, "/", "tableCount")
        .expect("table count")
        .parse()
        .expect("count");
    let paragraphs: i64 = prop(&file, "/", "paragraphCount")
        .expect("paragraph count")
        .parse()
        .expect("count");
    let removed = file.remove(&anchored).expect("remove with its table");
    let reopened = reopen(&removed);
    assert_eq!(
        prop(&reopened, "/", "tableCount"),
        Some((tables - 1).to_string())
    );
    assert_eq!(
        prop(&reopened, "/", "paragraphCount"),
        Some((paragraphs - 1).to_string())
    );
    // Every other paragraph of the 16 corpus files that used to be refused
    // takes a set (see `corpus_fidelity`); a plain one here.
    let first = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "Retitled" },
        )
        .expect("set");
    assert_eq!(
        text(&reopen(&first), "/body/p[1]").as_deref(),
        Some("Retitled")
    );
}

#[test]
fn native_paragraph_boundaries_agree_across_pages_views_and_edits() {
    let package = litchi_pages::Package::open(fixture("pages/basic.pages")).unwrap();
    let source = "A😀\r\nB\u{2028}C\u{2029}D\u{b}E\u{c}F\r";
    let commit = package.set_section_text(0_usize, source).unwrap();
    let file = open_bytes(commit.package().to_bytes().unwrap()).unwrap();
    assert_eq!(prop(&file, "/", "paragraphCount").as_deref(), Some("7"));
    assert_eq!(file.document().unwrap().paragraph_count().unwrap(), 7);
    assert_eq!(
        paragraphs(&file),
        ["A😀", "", "B\u{2028}C", "D", "E", "F", ""]
    );
    for value in ["\r", "\n", "\u{2029}", "\u{b}", "\u{c}"] {
        assert!(
            file.set(
                "/body/p[2]",
                props! { litchi_ops::Key::wire("text") => value }
            )
            .is_err()
        );
    }
    let updated = file
        .edit(|tx| {
            tx.set(
                "/body/p[2]",
                props! { litchi_ops::Key::wire("text") => "inserted" },
            )?;
            tx.set(
                "/body/p[5]",
                props! { litchi_ops::Key::wire("text") => "changed" },
            )
        })
        .unwrap();
    let updated = updated.into_file();
    let reopened = reopen(&updated);
    assert_eq!(text(&reopened, "/body/p[5]").as_deref(), Some("changed"));
    assert_eq!(text(&reopened, "/body/p[3]").as_deref(), Some("B\u{2028}C"));
    let package = litchi_pages::Package::from_bytes(&updated.to_bytes().unwrap()).unwrap();
    assert_eq!(
        package.section_text(0_usize).unwrap(),
        "A😀\rinserted\nB\u{2028}C\u{2029}D\u{b}changed\u{c}F\r"
    );
    #[cfg(feature = "markdown")]
    {
        use litchi_ops::markdown::ToMarkdown;
        let markdown = reopened.to_markdown().unwrap();
        assert!(markdown.contains("D\n\nchanged\n\nF"));
        assert!(!markdown.contains(['\r', '\u{2029}', '\u{b}', '\u{c}']));
    }
}

#[test]
fn page_layout_exports_table_cells_in_page_order() {
    let file = read("pages/floating-table.pages");
    let text = file.text().unwrap();
    for value in [
        "LAYOUT_TABLE_PAGE_MARKER",
        "TINY_A1",
        "TINY_B1",
        "TINY_A2",
        "TINY_B2",
    ] {
        assert_eq!(text.matches(value).count(), 1, "{text:?}");
    }
    assert!(text.starts_with("LAYOUT_TABLE_PAGE_MARKER\nTINY_A1\tTINY_B1\nTINY_A2\tTINY_B2"));
    assert!(!text.contains("TinyFloatingTable"));
    assert!(file.get("/body/tbl[1]").is_err());
    assert_eq!(file.query("tc").unwrap().count(), 0);
    let mut streamed = Vec::new();
    file.text_to(&mut streamed, Default::default()).unwrap();
    assert_eq!(streamed, text.as_bytes());
    #[cfg(feature = "markdown")]
    {
        use litchi_ops::markdown::ToMarkdown;
        let markdown = file.to_markdown().unwrap().replace("\\_", "_");
        assert!(markdown.starts_with("LAYOUT_TABLE_PAGE_MARKER"));
        assert!(markdown.contains("| TINY_A1 | TINY_B1 |"), "{markdown:?}");
        assert!(markdown.contains("| TINY_A2 | TINY_B2 |"), "{markdown:?}");
        assert!(!markdown.contains("TinyFloatingTable"));
    }
}

#[test]
fn page_layout_exports_floating_text_without_a_body() {
    let file = read("pages/floating-text.pages");
    let expected = "TEXT_BOX_rot30\nSHAPE_rot30";
    assert_eq!(file.text().unwrap(), expected);
    assert!(file.get("/body").is_err());
    let document = file.document().unwrap();
    assert_eq!(document.paragraph_count().unwrap(), 0);
    let mut streamed = Vec::new();
    file.text_to(&mut streamed, Default::default()).unwrap();
    assert_eq!(streamed, expected.as_bytes());
    streamed.clear();
    document
        .write_text_to(&mut streamed, Default::default())
        .unwrap();
    assert_eq!(streamed, expected.as_bytes());
    #[cfg(feature = "markdown")]
    {
        use litchi_ops::markdown::ToMarkdown;
        let markdown = file.to_markdown().unwrap().replace("\\_", "_");
        assert_eq!(markdown.trim(), "TEXT_BOX_rot30\n\nSHAPE_rot30");
    }
}

#[test]
fn text_view_and_read_only_paths_include_page_drawings() {
    use litchi_ops::view::Mode;

    let file = read("pages/floating-text.pages");
    let before = file.to_bytes().unwrap();
    let view = file.view(Mode::Text).unwrap();
    assert_eq!(view, "TEXT_BOX_rot30\nSHAPE_rot30\n");
    for (index, kind, expected) in [
        (1, "textbox", "TEXT_BOX_rot30"),
        (2, "shape", "SHAPE_rot30"),
    ] {
        let path = format!("/drawing[{index}]");
        assert_eq!(text(&file, &path).as_deref(), Some(expected));
        assert_eq!(prop(&file, &path, "type").as_deref(), Some(kind));
        assert_eq!(prop(&file, &path, "page").as_deref(), Some("1"));
        assert_eq!(prop(&file, &path, "text").as_deref(), Some(expected));
        assert!(file.view(Mode::Annotated).unwrap().contains(&path));
    }
    assert_eq!(file.query("drawing[page=1]").unwrap().count(), 2);
    assert_eq!(file.query("drawing[type=textbox]").unwrap().count(), 1);
    assert_eq!(file.query("drawing[page=2]").unwrap().count(), 0);
    assert!(file.get("/body").is_err());
    assert!(file.get("/drawing[3]").is_err());
    assert!(
        file.set(
            "/drawing[1]",
            props! { litchi_ops::Key::wire("text") => "x" }
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn a_page_table_has_a_drawing_path_and_no_body_cell_paths() {
    use litchi_ops::keys::drawing;
    use litchi_ops::view::Mode;

    let file = read("pages/floating-table.pages");
    let path = "/drawing[2]";
    let node = file.get(path).unwrap();
    assert_eq!(node.get(drawing::PAGE).unwrap(), Some(1));
    assert_eq!(node.get(drawing::ROWS).unwrap(), Some(2));
    assert_eq!(node.get(drawing::COLUMNS).unwrap(), Some(2));
    let table = "TINY_A1\tTINY_B1\nTINY_A2\tTINY_B2";
    assert_eq!(text(&file, path).as_deref(), Some(table));
    assert_eq!(prop(&file, path, "type").as_deref(), Some("table"));
    assert_eq!(
        prop(&file, path, "name").as_deref(),
        Some("TinyFloatingTable")
    );
    assert_eq!(prop(&file, path, "rows").as_deref(), Some("2"));
    assert_eq!(prop(&file, path, "columns").as_deref(), Some("2"));
    assert_eq!(prop(&file, "/drawing[1]", "rows"), None);
    assert_eq!(file.query("drawing[type=table]").unwrap().count(), 1);
    assert_eq!(file.query("tc").unwrap().count(), 0);
    assert!(file.get("/body/tbl[1]").is_err());
    assert_eq!(
        file.view(Mode::Text).unwrap(),
        format!("LAYOUT_TABLE_PAGE_MARKER\n{table}\n")
    );
}

#[test]
fn page_layout_keeps_stored_body_content_out_of_reads_and_edits() {
    let package =
        litchi_pages::Package::open(fixture("pages/body-table-cells-native.pages")).unwrap();
    let edit = package.edit_document_settings().unwrap();
    let mut settings = edit.settings();
    let mut options = settings.options();
    options.set_body_enabled(Some(false));
    settings.set_options(options);
    let layout = edit.set(settings).commit().unwrap().into_package();
    let bytes = layout.to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();

    assert!(!layout.sections().is_empty());
    assert!(!layout.body_tables().unwrap().is_empty());
    for key in ["sectionCount", "paragraphCount", "tableCount"] {
        assert_eq!(prop(&file, "/", key).as_deref(), Some("0"));
    }
    for path in ["/body", "/body/p[1]", "/section[1]", "/body/tbl[1]"] {
        assert!(file.get(path).is_err(), "{path}");
    }
    for selector in ["p", "section", "tc"] {
        assert_eq!(file.query(selector).unwrap().count(), 0);
    }
    let document = file.document().unwrap();
    assert_eq!(document.paragraph_count().unwrap(), 0);
    assert!(document.tables().unwrap().is_empty());
    assert_eq!(file.text().unwrap(), "");
    let mut streamed = Vec::new();
    file.text_to(&mut streamed, Default::default()).unwrap();
    assert!(streamed.is_empty());
    document
        .write_text_to(&mut streamed, Default::default())
        .unwrap();
    assert!(streamed.is_empty());
    #[cfg(feature = "markdown")]
    {
        use litchi_ops::markdown::ToMarkdown;
        assert!(file.to_markdown().unwrap().trim().is_empty());
    }
    for path in ["/body/p[1]", "/body/tbl[1]/tr[1]/tc[1]"] {
        assert!(
            file.set(path, props! {litchi_ops::Key::wire("text") => "hidden"})
                .is_err()
        );
        assert!(
            file.edit(|tx| tx.set(path, props! {litchi_ops::Key::wire("text") => "hidden"}))
                .is_err()
        );
    }
    assert!(file.add("/", NewNode::wire("section")).is_err());
    assert_eq!(file.to_bytes().unwrap(), bytes);

    let edit = layout.edit_document_settings().unwrap();
    options.set_body_enabled(Some(true));
    settings.set_options(options);
    let restored = edit.set(settings).commit().unwrap();
    let file = open_bytes(restored.package().to_bytes().unwrap()).unwrap();
    assert!(file.get("/body/tbl[1]").is_ok());
    assert!(file.get("/body/p[1]").is_ok());
}

#[test]
fn tables_read_cells_and_remove() {
    let file = read("pages/body-table-cells-native.pages");
    let rows = prop(&file, "/body/tbl[1]", "rows").expect("rows");
    assert!(rows.parse::<usize>().expect("count") > 0);
    let cells: Vec<_> = file
        .query("tc")
        .expect("query")
        .map(|node| node.expect("node").kind())
        .collect();
    assert!(!cells.is_empty());
    assert!(
        file.query("tc[type=text]").expect("query").next().is_some(),
        "the fixture holds text cells"
    );
    // The table takes part in a formula graph; a value write refreshes the
    // formulas that read it.
    let written = file
        .set(
            "/body/tbl[1]/tr[1]/tc[1]",
            props! { litchi_ops::Key::wire("text") => "x" },
        )
        .expect("a value write into a formula table");
    assert_eq!(
        prop(&reopen(&written), "/body/tbl[1]/tr[1]/tc[1]", "text").as_deref(),
        Some("x")
    );
    let tables = prop(&file, "/", "tableCount").expect("tables");
    let removed = file.remove("/body/tbl[1]").expect("remove the table");
    let reopened = reopen(&removed);
    let left: usize = prop(&reopened, "/", "tableCount")
        .expect("tables")
        .parse()
        .expect("count");
    assert_eq!(left + 1, tables.parse::<usize>().expect("count"));
}

#[test]
fn body_table_cell_comments_round_trip_through_the_unified_route() {
    let file = pages_comment_input();
    let cell = file
        .query("tc")
        .expect("query")
        .filter_map(|node| node.ok())
        .find(|node| {
            let path = node.path().to_string();
            prop(&file, &path, "comment").is_some()
        })
        .expect("a native cell comment")
        .path()
        .to_string();
    let original = file.to_bytes().expect("source bytes");
    let existing = prop(&file, &cell, "comment").expect("comment text");

    // A repeated root-comment write is an exact no-op, including the ZIP.
    let same = file
        .set(
            &cell,
            props! { litchi_ops::Key::wire("comment") => existing.as_str() },
        )
        .expect("same comment");
    assert_eq!(same.to_bytes().expect("same bytes"), original);

    let commit = file
        .edit(|tx| {
            tx.set(
                &cell,
                props! { litchi_ops::Key::wire("comment") => "D7 unified Pages root" },
            )
        })
        .expect("set comment");
    let edited = reopen(commit.file());
    assert_eq!(
        prop(&edited, &cell, "comment").as_deref(),
        Some("D7 unified Pages root")
    );

    // Null is the canonical clear operation.  The inverse is source-bound
    // and restores the exact package, including untouched comment metadata.
    let cleared = edited
        .set(
            &cell,
            props! { litchi_ops::Key::wire("comment") => litchi_ops::PropValue::Null },
        )
        .expect("clear comment");
    assert_eq!(prop(&reopen(&cleared), &cell, "comment"), None);
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().expect("inverse bytes"), original);

    // A selector outside the table is a terminal focused-route refusal.
    let error = file
        .set(
            "/body/tbl[999]/tr[1]/tc[1]",
            props! { litchi_ops::Key::wire("comment") => "must refuse" },
        )
        .expect_err("missing table");
    assert_eq!(error.code(), Code::PathNotFound);

    // The source handle and an unrelated cell remain unchanged.
    assert_eq!(file.to_bytes().expect("source unchanged"), original);
    let other = file
        .query("tc")
        .expect("query")
        .filter_map(|node| node.ok())
        .map(|node| node.path().to_string())
        .find(|path| path != &cell)
        .expect("another cell");
    assert_eq!(
        prop(&edited, &other, "text"),
        prop(&file, &other, "text"),
        "comment write stays local"
    );
}

#[test]
fn pages_cell_comment_schema_is_clearable() {
    let property = litchi_ops::schema(FileFormat::Pages)
        .element(ElementKind::Cell)
        .expect("cell schema")
        .property(litchi_ops::Key::wire("comment"))
        .expect("comment schema");
    assert!(property.get());
    assert!(property.set());
    assert!(property.clearable());
    assert!(!property.add());
}

#[test]
fn body_table_cell_comment_creates_a_root_from_a_rootless_file_cell() {
    let file = read("pages/body-table-cells-native.pages");
    let cell = "/body/tbl[1]/tr[2]/tc[2]";
    assert_eq!(prop(&file, cell, "comment"), None);
    let original = file.to_bytes().expect("source bytes");
    let added = file
        .set(
            cell,
            props! { litchi_ops::Key::wire("comment") => "D7 Pages created root" },
        )
        .expect("create root comment");
    assert_eq!(
        prop(&reopen(&added), cell, "comment").as_deref(),
        Some("D7 Pages created root")
    );
    let commit = file
        .edit(|tx| {
            tx.set(
                cell,
                props! { litchi_ops::Key::wire("comment") => "D7 Pages inverse root" },
            )
        })
        .expect("create root in a transaction");
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse root creation");
    assert_eq!(restored.to_bytes().expect("inverse bytes"), original);
}

#[test]
fn body_table_cell_comment_fast_path_keeps_typed_refusals_and_source_bytes() {
    let file = read("pages/body-table-cells-native.pages");
    let cell = "/body/tbl[1]/tr[2]/tc[2]";
    let original = file.to_bytes().expect("source bytes");
    let invalid_value = file
        .set(
            cell,
            props! { litchi_ops::Key::wire("comment") => litchi_ops::PropValue::from(vec![String::from("not text")]) },
        )
        .expect_err("numeric comment is invalid");
    assert_eq!(invalid_value.code(), Code::InvalidValue);
    let out_of_range = file
        .set(
            "/body/tbl[1]/tr[999]/tc[1]",
            props! { litchi_ops::Key::wire("comment") => "must refuse" },
        )
        .expect_err("out-of-range comment cell");
    assert_eq!(out_of_range.code(), Code::InvalidInput);
    assert_eq!(file.to_bytes().expect("source unchanged"), original);
}

#[test]
fn body_table_cell_comment_stale_recipient_and_batch_proofs_are_terminal_and_local() {
    let file = read("pages/body-table-comment-hidden-native-saved.pages");
    let populated = "/body/tbl[1]/tr[2]/tc[2]";
    let first = "/body/tbl[1]/tr[1]/tc[1]";
    let second = "/body/tbl[1]/tr[1]/tc[2]";
    assert!(prop(&file, populated, "comment").is_some());
    assert!(prop(&file, first, "comment").is_none());
    assert!(prop(&file, second, "comment").is_none());
    let original = file.to_bytes().expect("source bytes");

    let left = file
        .edit(|tx| {
            tx.set(
                first,
                props! { litchi_ops::Key::wire("comment") => "D7 stale left" },
            )
        })
        .expect("left edit");
    let right = file
        .edit(|tx| {
            tx.set(
                first,
                props! { litchi_ops::Key::wire("comment") => "D7 stale right" },
            )
        })
        .expect("right edit");
    let recipient = right.file().to_bytes().expect("recipient bytes");
    let stale = left
        .patch()
        .apply(right.file())
        .expect_err("stale patch recipient");
    assert_eq!(stale.code(), Code::InvalidInput);
    assert_eq!(
        right.file().to_bytes().expect("recipient unchanged"),
        recipient
    );

    let invalid = file
        .edit(|tx| {
            tx.set(
                first,
                props! { litchi_ops::Key::wire("comment") => "must not publish" },
            )?;
            tx.set(
                "/body/tbl[999]/tr[1]/tc[1]",
                props! { litchi_ops::Key::wire("comment") => "must refuse" },
            )
        })
        .expect_err("batch failure is atomic");
    assert_eq!(invalid.code(), Code::PathNotFound);
    assert_eq!(file.to_bytes().expect("source unchanged"), original);

    let before_comment = litchi_pages::Package::from_bytes(&original)
        .expect("leaf source")
        .body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("untouched comment read")
        .expect("untouched comment");
    let batch = file
        .edit(|tx| {
            tx.set(
                first,
                props! { litchi_ops::Key::wire("comment") => "D7 batch one" },
            )?;
            tx.set(
                second,
                props! { litchi_ops::Key::wire("comment") => "D7 batch two" },
            )
        })
        .expect("multi-cell batch");
    let reopened = reopen(batch.file());
    assert_eq!(
        prop(&reopened, first, "comment").as_deref(),
        Some("D7 batch one")
    );
    assert_eq!(
        prop(&reopened, second, "comment").as_deref(),
        Some("D7 batch two")
    );
    let after_bytes = reopened.to_bytes().expect("batch bytes");
    let after_comment = litchi_pages::Package::from_bytes(&after_bytes)
        .expect("reopen leaf")
        .body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("untouched comment reread")
        .expect("untouched comment after batch");
    assert_eq!(after_comment, before_comment, "untouched metadata/replies");
    let before_members = zip_members(&original);
    let after_members = zip_members(&after_bytes);
    assert_eq!(
        before_members.get("preview.jpg"),
        after_members.get("preview.jpg"),
        "untouched package member"
    );
}

const PAGES_COMMENT_CELL: &str = "/body/tbl[1]/tr[2]/tc[2]";

fn pages_probe_source(name: &str) -> Vec<u8> {
    std::fs::read(fixture(name)).expect("probe source")
}

#[inline(never)]
fn unified_pages_comment_read_impl(source: &[u8]) -> Option<String> {
    prop(
        &open_bytes(source.to_vec()).expect("unified Pages source"),
        PAGES_COMMENT_CELL,
        "comment",
    )
}

#[inline(never)]
fn direct_pages_comment_read_impl(source: &[u8]) -> Option<String> {
    litchi_pages::Package::from_bytes(source)
        .expect("direct Pages source")
        .body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("direct Pages comment read")
        .map(|comment| comment.text().to_owned())
}

#[inline(never)]
fn unified_pages_comment_create_impl(source: &[u8]) -> Vec<u8> {
    open_bytes(source.to_vec())
        .expect("unified Pages source")
        .set(
            PAGES_COMMENT_CELL,
            props! { litchi_ops::Key::wire("comment") => "D7 Pages measured create" },
        )
        .expect("unified Pages create")
        .to_bytes()
        .expect("unified Pages bytes")
}

#[inline(never)]
fn direct_pages_comment_create_impl(source: &[u8]) -> Vec<u8> {
    let commit = litchi_pages::Package::from_bytes(source)
        .expect("direct Pages source")
        .edit_body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("direct Pages target")
        .set("D7 Pages measured create")
        .expect("direct Pages create")
        .commit()
        .expect("direct Pages commit");
    let mut bytes = Vec::new();
    commit
        .package()
        .write_to(&mut bytes)
        .expect("direct Pages bytes");
    bytes
}

#[inline(never)]
fn unified_pages_comment_replace_impl(source: &[u8]) -> Vec<u8> {
    open_bytes(source.to_vec())
        .expect("unified Pages source")
        .set(
            PAGES_COMMENT_CELL,
            props! { litchi_ops::Key::wire("comment") => "D7 Pages measured replace" },
        )
        .expect("unified Pages replace")
        .to_bytes()
        .expect("unified Pages bytes")
}

#[inline(never)]
fn direct_pages_comment_replace_impl(source: &[u8]) -> Vec<u8> {
    let commit = litchi_pages::Package::from_bytes(source)
        .expect("direct Pages source")
        .edit_body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("direct Pages target")
        .set("D7 Pages measured replace")
        .expect("direct Pages replace")
        .commit()
        .expect("direct Pages commit");
    let mut bytes = Vec::new();
    commit
        .package()
        .write_to(&mut bytes)
        .expect("direct Pages bytes");
    bytes
}

#[inline(never)]
fn unified_pages_comment_clear_impl(source: &[u8]) -> Vec<u8> {
    open_bytes(source.to_vec())
        .expect("unified Pages source")
        .set(
            PAGES_COMMENT_CELL,
            props! { litchi_ops::Key::wire("comment") => litchi_ops::PropValue::Null },
        )
        .expect("unified Pages clear")
        .to_bytes()
        .expect("unified Pages bytes")
}

#[inline(never)]
fn direct_pages_comment_clear_impl(source: &[u8]) -> Vec<u8> {
    let commit = litchi_pages::Package::from_bytes(source)
        .expect("direct Pages source")
        .edit_body_table_cell_comment(
            litchi_pages::BodyTableSelector::index(0),
            litchi_pages::table::format::At::new(1, 1),
        )
        .expect("direct Pages target")
        .clear()
        .expect("direct Pages clear")
        .commit()
        .expect("direct Pages commit");
    let mut bytes = Vec::new();
    commit
        .package()
        .write_to(&mut bytes)
        .expect("direct Pages bytes");
    bytes
}

#[inline(never)]
fn unified_pages_comment_read_route(source: &[u8]) -> Option<String> {
    unified_pages_comment_read_impl(source)
}

#[inline(never)]
fn direct_pages_comment_read_route(source: &[u8]) -> Option<String> {
    direct_pages_comment_read_impl(source)
}

#[inline(never)]
fn unified_pages_comment_create_route(source: &[u8]) -> Vec<u8> {
    unified_pages_comment_create_impl(source)
}

#[inline(never)]
fn direct_pages_comment_create_route(source: &[u8]) -> Vec<u8> {
    direct_pages_comment_create_impl(source)
}

#[inline(never)]
fn unified_pages_comment_replace_route(source: &[u8]) -> Vec<u8> {
    unified_pages_comment_replace_impl(source)
}

#[inline(never)]
fn direct_pages_comment_replace_route(source: &[u8]) -> Vec<u8> {
    direct_pages_comment_replace_impl(source)
}

#[inline(never)]
fn unified_pages_comment_clear_route(source: &[u8]) -> Vec<u8> {
    unified_pages_comment_clear_impl(source)
}

#[inline(never)]
fn direct_pages_comment_clear_route(source: &[u8]) -> Vec<u8> {
    direct_pages_comment_clear_impl(source)
}

fn pages_comment_route_check(
    source: &[u8],
    unified: fn(&[u8]) -> Vec<u8>,
    direct: fn(&[u8]) -> Vec<u8>,
    warmup_unified: fn(&[u8]) -> Vec<u8>,
    warmup_direct: fn(&[u8]) -> Vec<u8>,
) {
    let expected = warmup_direct(source);
    assert_eq!(warmup_unified(source), expected, "unified/direct output");
    let output = unified(source);
    assert_eq!(output, expected, "Pages ABBA output");
    std::hint::black_box(output);
    let output = direct(source);
    assert_eq!(output, expected, "Pages ABBA output");
    std::hint::black_box(output);
    let output = direct(source);
    assert_eq!(output, expected, "Pages ABBA output");
    std::hint::black_box(output);
    let output = unified(source);
    assert_eq!(output, expected, "Pages ABBA output");
    std::hint::black_box(output);
}

#[test]
#[ignore = "release callgrind ABBA probe; run explicitly"]
fn pages_comment_read_full_file_cost_abba() {
    let source = pages_probe_source("pages/body-table-comment-hidden-native-saved.pages");
    let expected = direct_pages_comment_read_impl(&source);
    assert_eq!(unified_pages_comment_read_impl(&source), expected);
    assert_eq!(
        source,
        pages_probe_source("pages/body-table-comment-hidden-native-saved.pages")
    );
    let output = unified_pages_comment_read_route(&source);
    assert_eq!(output, expected, "Pages read ABBA output");
    std::hint::black_box(output);
    let output = direct_pages_comment_read_route(&source);
    assert_eq!(output, expected, "Pages read ABBA output");
    std::hint::black_box(output);
    let output = direct_pages_comment_read_route(&source);
    assert_eq!(output, expected, "Pages read ABBA output");
    std::hint::black_box(output);
    let output = unified_pages_comment_read_route(&source);
    assert_eq!(output, expected, "Pages read ABBA output");
    std::hint::black_box(output);
}

#[test]
#[ignore = "release callgrind ABBA probe; run explicitly"]
fn pages_comment_create_full_file_cost_abba() {
    let source = pages_probe_source("pages/body-table-cells-native.pages");
    pages_comment_route_check(
        &source,
        unified_pages_comment_create_route,
        direct_pages_comment_create_route,
        unified_pages_comment_create_impl,
        direct_pages_comment_create_impl,
    );
}

#[test]
#[ignore = "release callgrind ABBA probe; run explicitly"]
fn pages_comment_replace_full_file_cost_abba() {
    let source = pages_comment_input().to_bytes().expect("root-only source");
    pages_comment_route_check(
        &source,
        unified_pages_comment_replace_route,
        direct_pages_comment_replace_route,
        unified_pages_comment_replace_impl,
        direct_pages_comment_replace_impl,
    );
}

#[test]
#[ignore = "release callgrind ABBA probe; run explicitly"]
fn pages_comment_clear_full_file_cost_abba() {
    let source = pages_comment_input().to_bytes().expect("root-only source");
    pages_comment_route_check(
        &source,
        unified_pages_comment_clear_route,
        direct_pages_comment_clear_route,
        unified_pages_comment_clear_impl,
        direct_pages_comment_clear_impl,
    );
}

#[test]
fn section_names_and_text() {
    let file = read("pages/body-sections-unicode.pages");
    let named = file
        .set(
            "/section[1]",
            props! { litchi_ops::Key::wire("name") => "Opening" },
        )
        .expect("name");
    let reopened = reopen(&named);
    assert_eq!(
        prop(&reopened, "/section[1]", "name").as_deref(),
        Some("Opening")
    );
    let error = file
        .set(
            "/section[1]",
            props! { litchi_ops::Key::wire("paragraphCount") => 3 },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

#[test]
fn headers_and_footers_are_read_and_written() {
    let file = read("pages/basic.pages");
    // One header and one footer per template (first, even, odd) and slot.
    assert_eq!(file.query("header").expect("query").count(), 9);
    assert_eq!(file.query("footer").expect("query").count(), 9);
    assert_eq!(
        prop(&file, "/section[1]/header[1]", "template").as_deref(),
        Some("first")
    );
    let edited = file
        .set(
            "/section[1]/footer[3]",
            props! { litchi_ops::Key::wire("text") => "Page footer" },
        )
        .expect("footer set");
    let reopened = reopen(&edited);
    assert_eq!(
        text(&reopened, "/section[1]/footer[3]").as_deref(),
        Some("Page footer")
    );
    assert_eq!(paragraphs(&reopened), paragraphs(&file));
    assert!(reopened.text().unwrap().contains("Page footer"));
    #[cfg(feature = "markdown")]
    assert!(
        litchi_ops::markdown::ToMarkdown::to_markdown(&reopened)
            .unwrap()
            .contains("Page footer")
    );
}

#[test]
fn text_blocks_keep_tables_notes_and_page_regions_together() {
    use litchi_core::TextOutputOptions;

    let source = read("pages/body-table-read-native.pages");
    let noted = source
        .add(
            "/body/p[1]",
            NewNode::wire("footnote").prop(litchi_ops::Key::wire("text"), "Source note"),
        )
        .unwrap()
        .file;
    let file = reopen(
        &noted
            .set(
                "/section[1]/footer[3]",
                props! { litchi_ops::Key::wire("text") => "Footer slot" },
            )
            .unwrap(),
    );
    let text = file.text().unwrap();
    for expected in ["Alpha", "Source note", "Footer slot"] {
        assert_eq!(text.matches(expected).count(), 1, "{text}");
    }
    assert!(!text.contains('\u{fffc}'));
    let mut raw = Vec::new();
    let options = TextOutputOptions::new("\n", "\n", text.len() as u64, 16);
    file.text_to(&mut raw, options).unwrap();
    assert_eq!(raw, text.as_bytes());
    #[cfg(feature = "markdown")]
    {
        let md = litchi_ops::markdown::ToMarkdown::to_markdown(&file).unwrap();
        for expected in ["Alpha", "Source note", "Footer slot"] {
            assert_eq!(md.matches(expected).count(), 1, "{md}");
        }
    }
}

#[test]
fn footnotes_are_added_written_and_removed() {
    let file = read("pages/basic.pages");
    assert_eq!(prop(&file, "/footnotes", "count").as_deref(), Some("0"));
    let litchi_ops::Added {
        file: noted, path, ..
    } = file
        .add(
            "/body/p[2]",
            NewNode::wire("footnote").prop(litchi_ops::Key::wire("text"), "A note"),
        )
        .expect("add footnote");
    assert_eq!(path.to_string(), "/footnotes/footnote[1]");
    let reopened = reopen(&noted);
    assert_eq!(
        text(&reopened, "/footnotes/footnote[1]").as_deref(),
        Some("A note")
    );
    assert!(reopened.text().unwrap().contains("A note"));
    #[cfg(feature = "markdown")]
    {
        let md = litchi_ops::markdown::ToMarkdown::to_markdown(&reopened).unwrap();
        assert!(md.contains("verification[^fn-1]"), "{md}");
        assert!(md.contains("[^fn-1]: A note"), "{md}");
    }
    // The anchor sits at the end of the paragraph, which keeps its text.
    assert_eq!(
        text(&reopened, "/body/p[2]").as_deref(),
        Some("Buffa lazy-view migration verification")
    );
    assert_eq!(
        prop(&reopened, "/body/p[2]", "objects").as_deref(),
        Some("1")
    );
    let rewritten = noted
        .set(
            "/footnotes/footnote[1]",
            props! { litchi_ops::Key::wire("text") => "Revised" },
        )
        .expect("set footnote");
    assert_eq!(
        text(&reopen(&rewritten), "/footnotes/footnote[1]").as_deref(),
        Some("Revised")
    );
    let removed = rewritten.remove("/footnotes/footnote[1]").expect("remove");
    let reopened = reopen(&removed);
    assert_eq!(prop(&reopened, "/footnotes", "count").as_deref(), Some("0"));
    assert_eq!(paragraphs(&reopened), paragraphs(&file));
}

#[test]
fn metadata_writes_through_the_metadata_path() {
    let file = read("pages/basic.pages");
    let edited = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => "Quarterly", litchi_ops::Key::wire("author") => "Ryker", litchi_ops::Key::wire("keywords") => "q3" },
        )
        .expect("metadata");
    let metadata = reopen(&edited).metadata().expect("read").expect("present");
    assert_eq!(metadata.title.as_deref(), Some("Quarterly"));
    assert_eq!(metadata.author.as_deref(), Some("Ryker"));
    assert_eq!(metadata.keywords, ["q3"]);
    let cleared = edited
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => litchi_ops::PropValue::Null },
        )
        .expect("clear");
    assert_eq!(cleared.metadata().unwrap().unwrap().title, None);
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("subject") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("bogus") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn create_builds_the_minimal_document() {
    let file = create(FileFormat::Pages).expect("create");
    assert!(matches!(file, File::Pages(_)));
    assert_eq!(paragraphs(&file), [""]);
    let edited = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "Hello" },
        )
        .expect("set");
    let edited = edited
        .add(
            "/body",
            NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "World"),
        )
        .expect("add")
        .file;
    assert_eq!(paragraphs(&reopen(&edited)), ["Hello", "World"]);
    assert_eq!(
        create(FileFormat::Pages).unwrap().to_bytes().unwrap(),
        file.to_bytes().unwrap(),
        "creation is deterministic"
    );
    let capabilities = Capabilities::of(FileFormat::Pages);
    for verb in [
        Verb::Create,
        Verb::Add,
        Verb::Remove,
        Verb::Move,
        Verb::Swap,
        Verb::Set,
    ] {
        assert!(capabilities.verb(verb).is_supported(), "{verb:?}");
    }
}

#[test]
fn package_directories_open_save_in_place_and_save_as_single_files() {
    let file = open(fixture("directory/pages/basic.pages")).expect("open directory");
    assert!(matches!(file, File::Pages(_)));
    assert_eq!(
        paragraphs(&file),
        paragraphs(&read("pages/basic.pages")),
        "the directory reads like its single-file form"
    );
    let edited = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "From a directory" },
        )
        .expect("set");
    let directory = tempfile::tempdir().expect("tempdir");
    let path = directory.path().join("converted.pages");
    edited.save_as(&path).expect("save as");
    let reopened = open(&path).expect("reopen");
    assert_eq!(
        text(&reopened, "/body/p[1]").as_deref(),
        Some("From a directory")
    );
    assert!(path.is_file());

    // `save()` writes a directory-opened package back as a directory,
    // and the bundle reopens to the same bytes.
    let bundle = directory.path().join("bundle.pages");
    copy_tree(&fixture("directory/pages/basic.pages"), &bundle);
    let file = open(&bundle).expect("open copy");
    let edited = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "Saved in place" },
        )
        .expect("set");
    edited.save().expect("save in place");
    assert!(bundle.join("Index.zip").is_file());
    let reopened = open(&bundle).expect("reopen bundle");
    assert_eq!(
        text(&reopened, "/body/p[1]").as_deref(),
        Some("Saved in place")
    );
    assert_eq!(reopened.to_bytes().unwrap(), edited.to_bytes().unwrap());
}

fn copy_tree(from: &std::path::Path, to: &std::path::Path) {
    std::fs::create_dir_all(to).expect("mkdir");
    for entry in std::fs::read_dir(from).expect("read dir") {
        let entry = entry.expect("entry");
        let target = to.join(entry.file_name());
        if entry.file_type().expect("type").is_dir() {
            copy_tree(&entry.path(), &target);
        } else {
            std::fs::copy(entry.path(), target).expect("copy");
        }
    }
}

#[test]
fn a_batch_of_paragraph_sets_is_one_leaf_transaction() {
    let file = read("pages/basic.pages");
    let commit = file
        .edit(|tx| {
            for round in 0..100 {
                for index in 1..=3 {
                    tx.set(
                        &format!("/body/p[{index}]"),
                        props! { litchi_ops::Key::wire("text") => format!("round {round} paragraph {index}") },
                    )?;
                }
            }
            Ok(())
        })
        .expect("edit");
    assert_eq!(commit.diagnostics().operations(), 300);
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(
        paragraphs(&reopen(commit.file())),
        [
            "round 99 paragraph 1",
            "round 99 paragraph 2",
            "round 99 paragraph 3"
        ]
    );
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn a_batch_mixing_structure_and_sets_keeps_its_order() {
    let file = read("pages/basic.pages");
    let commit = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "A" },
            )?;
            tx.add(
                "/body",
                NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "B"),
            )?;
            tx.set(
                "/body/p[4]",
                props! { litchi_ops::Key::wire("text") => "C" },
            )?;
            tx.remove("/body/p[2]")?;
            Ok(())
        })
        .expect("edit");
    assert_eq!(paragraphs(&reopen(commit.file())), ["A", "2026-08-07", "C"]);
}

#[test]
fn paragraph_fonts_are_written() {
    let file = read("pages/basic.pages");
    let styled = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("font.bold") => true, litchi_ops::Key::wire("font.size") => "20pt", litchi_ops::Key::wire("font.color") => "0000FF" },
        )
        .expect("style a paragraph");
    let bytes = styled.to_bytes().expect("publish");
    let package = litchi_pages::Package::from_bytes(&bytes).expect("leaf");
    let runs = package.section_text_runs(0).expect("runs");
    assert_eq!(runs[0].style().bold, Some(true));
    assert_eq!(runs[0].style().size, Some(20.0));
    assert_eq!(runs[0].style().color, Some([0, 0, 255]));
    assert_eq!(
        text(&reopen(&styled), "/body/p[1]"),
        text(&file, "/body/p[1]")
    );
    let commit = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("font.italic") => true },
            )
        })
        .expect("italic");
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    let error = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("font.size") => "-3pt" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn body_table_cells_take_values() {
    let file = read("pages/body-table-catalog-native.pages");
    let written = file
        .edit(|tx| {
            tx.set(
                "/body/tbl[1]/tr[1]/tc[1]",
                props! { litchi_ops::Key::wire("text") => "Header" },
            )?;
            tx.set(
                "/body/tbl[1]/tr[2]/tc[2]",
                props! { litchi_ops::Key::wire("value") => 12.5 },
            )?;
            Ok(())
        })
        .expect("cell values");
    let reopened = reopen(written.file());
    assert_eq!(
        text(&reopened, "/body/tbl[1]/tr[1]/tc[1]").as_deref(),
        Some("Header")
    );
    assert_eq!(
        prop(&reopened, "/body/tbl[1]/tr[2]/tc[2]", "type").as_deref(),
        Some("number")
    );
    let restored = written
        .patch()
        .inverse()
        .apply(written.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    let cleared = written
        .file()
        .set(
            "/body/tbl[1]/tr[1]/tc[1]",
            props! { litchi_ops::Key::wire("value") => litchi_ops::PropValue::Null },
        )
        .expect("clear");
    assert_eq!(
        prop(&reopen(&cleared), "/body/tbl[1]/tr[1]/tc[1]", "type").as_deref(),
        Some("empty")
    );
}

#[test]
fn a_native_chart_is_not_a_broken_table() {
    let file = read("pages/chart-grid-authored-native.pages");
    assert_eq!(
        file.get("/body/chart[1]").unwrap().kind(),
        ElementKind::Chart
    );
    assert!(file.find("/body/chart[1]").unwrap().is_some());
    assert_eq!(file.query("chart").unwrap().count(), 1);
    let edited = file
        .set(
            "/body/chart[1]",
            props! { litchi_ops::Key::wire("font.size") => "17pt" },
        )
        .unwrap();
    assert!(edited.get("/body/chart[1]").is_ok());
    for document in [&file, &edited] {
        assert_eq!(
            document.get("/body/tbl[1]").unwrap_err().code(),
            Code::PathNotFound
        );
        assert_eq!(document.query("table").unwrap().count(), 0);
        assert!(document.document().unwrap().tables().unwrap().is_empty());
    }
}

#[test]
fn sections_are_added_and_removed() {
    // A section break and a copy of the page
    // masters, headers and footers of the section it follows.
    let file = read("pages/basic.pages");
    let litchi_ops::Added {
        file: added, path, ..
    } = file
        .add(
            "/",
            NewNode::wire("section").prop(litchi_ops::Key::wire("name"), "Appendix"),
        )
        .expect("add section");
    assert_eq!(path.to_string(), "/section[2]");
    let reopened = reopen(&added);
    assert_eq!(prop(&reopened, "/", "sectionCount").as_deref(), Some("2"));
    assert_eq!(
        prop(&reopened, "/section[2]", "name").as_deref(),
        Some("Appendix")
    );
    assert_eq!(text(&reopened, "/section[2]").as_deref(), Some(""));
    assert_eq!(text(&reopened, "/section[1]"), text(&file, "/section[1]"));
    assert_eq!(
        reopened
            .query("section[2] > footer")
            .expect("query")
            .count(),
        file.query("section[1] > footer").expect("query").count()
    );
    // The first section cannot be removed, nor preceded.
    let error = reopened.remove("/section[1]").expect_err("first section");
    assert_eq!(error.code(), Code::InvalidArgument);
    let error = file
        .add("/", NewNode::wire("section").at(Placement::Start))
        .expect_err("before the first section");
    assert_eq!(error.code(), Code::InvalidArgument);
    // Text written into the new section joins the first one on removal.
    let written = reopened
        .set(
            "/section[2]",
            props! { litchi_ops::Key::wire("text") => "Tail" },
        )
        .expect("set");
    let removed = written.remove("/section[2]").expect("remove section");
    let removed = reopen(&removed);
    assert_eq!(prop(&removed, "/", "sectionCount").as_deref(), Some("1"));
    assert_eq!(
        text(&removed, "/section[1]"),
        text(&file, "/section[1]").map(|text| format!("{text}Tail"))
    );
}

#[test]
fn body_tables_reject_an_empty_name() {
    let error = read("pages/body-table-visible.pages")
        .add(
            "/body",
            NewNode::wire("table")
                .prop(litchi_ops::Key::wire("data"), "a,b;c,d")
                .prop(litchi_ops::Key::wire("name"), ""),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("name"));
}

#[test]
fn body_tables_are_added_with_seeded_text() {
    let file = read("pages/body-table-visible.pages");
    let tables: usize = prop(&file, "/", "tableCount")
        .expect("tables")
        .parse()
        .expect("count");
    let paragraphs_before = paragraphs(&file).len();
    let added = file
        .add(
            "/body",
            NewNode::wire("tbl")
                .prop(litchi_ops::Key::wire("name"), "Budget")
                .prop(litchi_ops::Key::wire("data"), "Item,Cost;Paper,3")
                .at(Placement::Position(litchi_core::Position::new(0))),
        )
        .expect("table");
    let reopened = reopen(&added.file);
    let path = added.path.to_string();
    assert!(path.starts_with("/body/tbl["), "{path}");
    assert_eq!(prop(&reopened, &path, "name").as_deref(), Some("Budget"));
    assert_eq!(prop(&reopened, &path, "rows").as_deref(), Some("2"));
    assert_eq!(prop(&reopened, &path, "columns").as_deref(), Some("2"));
    assert_eq!(
        text(&reopened, &format!("{path}/tr[2]/tc[1]")).as_deref(),
        Some("Paper")
    );
    assert_eq!(
        prop(&reopened, "/", "tableCount").as_deref(),
        Some((tables + 1).to_string().as_str())
    );
    // The table anchors in a paragraph of its own, at the placement.
    assert_eq!(paragraphs(&reopened).len(), paragraphs_before + 1);
    assert_eq!(
        prop(&reopened, "/body/p[1]", "objects").as_deref(),
        Some("1")
    );
    let edited = file
        .edit(|tx| {
            tx.add(
                "/body",
                NewNode::wire("tbl")
                    .prop(litchi_ops::Key::wire("rows"), 2)
                    .prop(litchi_ops::Key::wire("cols"), 2),
            )?;
            Ok(())
        })
        .expect("edit");
    let restored = edited
        .patch()
        .inverse()
        .apply(edited.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    // Removing the new table's paragraph removes the table with it.
    let removed = reopened.remove("/body/p[1]").expect("remove");
    assert_eq!(
        prop(&reopen(&removed), "/", "tableCount").as_deref(),
        Some(tables.to_string().as_str())
    );
    // A document without a body table has no structure to copy.
    let error = read("pages/basic.pages")
        .add(
            "/body",
            NewNode::wire("tbl")
                .prop(litchi_ops::Key::wire("rows"), 2)
                .prop(litchi_ops::Key::wire("cols"), 2),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let error = file
        .add(
            "/body/p[1]",
            NewNode::wire("tbl")
                .prop(litchi_ops::Key::wire("rows"), 2)
                .prop(litchi_ops::Key::wire("cols"), 2),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
}

#[test]
fn endnotes_follow_the_native_document_or_section_placement() {
    let original = read("pages/basic.pages");
    let before = original.to_bytes().unwrap();
    for scope in ["document", "section"] {
        let node = NewNode::wire("endnote")
            .prop(litchi_ops::Key::wire("scope"), scope)
            .prop(litchi_ops::Key::wire("text"), "Source α");
        let added = original.add("/body/p[2]", node).unwrap();
        let path = "/endnotes/endnote[1]";
        assert_eq!(added.path.to_string(), path);
        let file = reopen(&added.file);
        assert_eq!(text(&file, path).as_deref(), Some("Source α"));
        assert_eq!(prop(&file, path, "scope").as_deref(), Some(scope));
        assert_eq!(file.query("endnote").unwrap().count(), 1);
        assert_eq!(file.query("footnote").unwrap().count(), 0);
        let same = file
            .set(path, props! {litchi_ops::Key::wire("text") => "Source α"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        let conflict = file
            .add(
                "/body/p[1]",
                NewNode::wire("footnote").prop(litchi_ops::Key::wire("text"), "mixed"),
            )
            .unwrap_err();
        assert_eq!(conflict.code(), Code::UnsupportedCapability);
        let changed = file
            .set(path, props! {litchi_ops::Key::wire("text") => "Revised"})
            .unwrap();
        assert_eq!(text(&reopen(&changed), path).as_deref(), Some("Revised"));
        let removed = reopen(&changed.remove(path).unwrap());
        assert_eq!(prop(&removed, "/endnotes", "count").as_deref(), Some("0"));
        assert_eq!(paragraphs(&removed), paragraphs(&original));
    }
    let items = litchi_ops::batch::from_bytes(
        br#"[
        {"command":"add","parent":"/endnotes","type":"endnote","props":{"text":"First"}},
        {"command":"set","path":"/endnotes/endnote[1]","props":{"text":"Updated"}}
    ]"#,
        &Default::default(),
    )
    .unwrap();
    let commit = original
        .batch(&items, litchi_ops::BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        text(&reopen(commit.file()), "/endnotes/endnote[1]").as_deref(),
        Some("Updated")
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
}

#[test]
fn note_placement_is_checked_before_editing() {
    let file = read("pages/basic.pages");
    let first = file
        .add(
            "/body/p[1]",
            NewNode::wire("endnote").prop(litchi_ops::Key::wire("text"), "Alpha"),
        )
        .unwrap()
        .file;
    let before = first.to_bytes().unwrap();
    for placement in [
        Placement::Start,
        Placement::Position(litchi_ops::path::Position::new(777)),
        Placement::before("/endnotes/endnote[1]").unwrap(),
        Placement::after("/endnotes/endnote[99]").unwrap(),
    ] {
        let node = NewNode::wire("endnote")
            .prop(litchi_ops::Key::wire("text"), "Beta")
            .at(placement);
        assert_eq!(
            first.add("/endnotes", node).unwrap_err().code(),
            Code::UnsupportedCapability
        );
        assert_eq!(first.to_bytes().unwrap(), before);
    }
    let second = first
        .add(
            "/endnotes",
            NewNode::wire("endnote")
                .prop(litchi_ops::Key::wire("text"), "Beta")
                .at(Placement::End),
        )
        .unwrap();
    assert_eq!(
        text(&reopen(&second.file), "/endnotes/endnote[2]").as_deref(),
        Some("Beta")
    );
}

#[test]
fn first_endnote_charges_settings_and_final_snapshot() {
    use litchi_ops::transaction::SemanticLimits;
    let file = read("pages/basic.pages");
    let before = file.to_bytes().unwrap();
    let settings = litchi_pages::Package::from_bytes(&before)
        .unwrap()
        .prepare_body_notes(litchi_pages::footnote::Kind::DocumentEndnotes)
        .unwrap();
    let middle = settings.package().to_bytes().unwrap().len();
    let node = || NewNode::wire("endnote").prop(litchi_ops::Key::wire("text"), "Alpha");
    let add = |budget| {
        file.edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(
                SemanticLimits::builder()
                    .max_snapshot_bytes(budget)
                    .unwrap()
                    .build()
                    .unwrap(),
            ),
            |e| e.add("/body/p[1]", node()),
        )
    };
    let final_size = file
        .add("/body/p[1]", node())
        .unwrap()
        .file
        .to_bytes()
        .unwrap()
        .len();
    let total = middle + final_size;
    for budget in [final_size + 1, total - 1] {
        assert_eq!(add(budget).unwrap_err().code(), Code::LimitExceeded);
    }
    let added = add(total).unwrap();
    assert_eq!(added.diagnostics().snapshot_bytes(), total);
    let second = added.file().edit(|e| e.add("/body/p[2]", node())).unwrap();
    assert_eq!(
        second.diagnostics().snapshot_bytes(),
        second.file().to_bytes().unwrap().len()
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn unknown_note_placement_refuses_note_reads_only() {
    use litchi_ops::format::iwork::LeafError;
    use litchi_ops::query::{Plan, Query};
    use litchi_pages::{document_settings, footnote};
    let package = litchi_pages::Package::new().unwrap();
    let note = package
        .insert_body_footnote(
            footnote::body::Position::from_utf16_index(0).unwrap(),
            "note text",
            None,
        )
        .unwrap()
        .into_package();
    let edit = note.edit_document_settings().unwrap();
    let mut settings = edit.settings();
    let mut notes = settings.footnotes();
    notes.kind = Some(footnote::Kind::Unknown(17));
    settings.set_footnotes(notes).unwrap();
    let unknown = edit.set(settings).commit().unwrap().into_package();
    assert_eq!(unknown.body_footnotes().unwrap().len(), 1);
    let file = open_bytes(unknown.to_bytes().unwrap()).unwrap();
    let refused = |err: litchi_ops::Error| {
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert!(matches!(
            err.leaf(),
            litchi_ops::error::Source::Iwork(LeafError::PagesSettings(
                document_settings::Error::Refused(document_settings::Refusal::UnknownNoteKind)
            ))
        ));
    };
    for (group, kind) in [("/footnotes", "footnote"), ("/endnotes", "endnote")] {
        let path = format!("{group}/{kind}[1]");
        refused(file.get(group).err().unwrap());
        refused(file.find(&path[..]).err().unwrap());
        refused(file.query(kind).err().unwrap());
        let query = Query::parse(kind).unwrap();
        let plan = Plan::compile(&query, FileFormat::Pages).unwrap();
        refused(file.query(&plan).err().unwrap());
    }
    #[cfg(feature = "markdown")]
    {
        use litchi_ops::markdown::ToMarkdown;
        refused(file.to_markdown().unwrap_err());
    }
    assert!(file.get("/body/p[1]").is_ok());
    assert_eq!(file.query("p").unwrap().count(), 1);
    assert_eq!(file.query("p:contains(endnote)").unwrap().count(), 0);
}

#[test]
fn inline_text_boxes_are_read_at_the_body_anchor() {
    use litchi_pages::drawable::{Point, Size};
    let source = std::fs::read(fixture("pages/basic.pages")).unwrap();
    let package = litchi_pages::Package::from_bytes(&source).unwrap();
    let mut edit = package.edit_body_media();
    edit.add_text_box(
        litchi_pages::TextPosition::ZERO,
        "Inline text",
        Point { x: 10.0, y: 20.0 },
        Size {
            width: 100.0,
            height: 40.0,
        },
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let file = open_bytes(commit.package().to_bytes().unwrap()).unwrap();
    assert!(file.text().unwrap().contains("Inline text"));
    assert_eq!(file.query("drawing").unwrap().count(), 0);
    #[cfg(feature = "markdown")]
    assert!(
        litchi_ops::markdown::ToMarkdown::to_markdown(&file)
            .unwrap()
            .starts_with("Inline text\n\n")
    );
}

#[test]
fn page_number_preserves_both_sides_and_other_slots_on_reads() {
    use litchi_pages::number_attachment::{
        Target, TextNumberAttachmentKind, TextNumberAttachmentSettings,
    };
    use litchi_pages::{HeaderFooterSelector, Kind, Template, TextPosition};
    let file = read("pages/basic.pages")
        .set(
            "/section[1]/header[1]",
            props! { litchi_ops::Key::wire("text") => "Left Right" },
        )
        .unwrap()
        .set(
            "/section[1]/footer[3]",
            props! { litchi_ops::Key::wire("text") => "Plain footer" },
        )
        .unwrap();
    let package = litchi_pages::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let slot = HeaderFooterSelector::index(0, Template::First, Kind::Header, 0);
    let mut edit = package
        .edit_number_attachments(Target::HeaderFooter(slot))
        .unwrap();
    edit.insert(
        TextPosition::from_utf16_index(5).unwrap(),
        TextNumberAttachmentSettings::new(TextNumberAttachmentKind::PageNumber),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let package = commit.package();
    assert!(
        package
            .edit_header_footer_text(slot)
            .unwrap()
            .set("new")
            .is_err()
    );
    let file = open_bytes(package.to_bytes().unwrap()).unwrap();
    let check = |value: &str| {
        for part in ["Left", "Right", "Plain footer"] {
            assert!(value.contains(part), "{value}");
        }
    };
    check(&file.text().unwrap());
    #[cfg(feature = "markdown")]
    check(&litchi_ops::markdown::ToMarkdown::to_markdown(&file).unwrap());
}

#[test]
fn streaming_pages_text_includes_tables_and_respects_output_limits() {
    use litchi_core::TextOutputOptions;
    let file = read("pages/body-table-read-native.pages");
    let text = file.text().unwrap();
    let mut bytes = Vec::new();
    let report = file
        .text_to(&mut bytes, TextOutputOptions::default())
        .unwrap();
    assert!(text.contains("Alpha\t12.5\tTRUE\t北京"));
    assert_eq!(bytes, text.as_bytes());
    assert_eq!(report.bytes_written(), bytes.len() as u64);
    bytes.clear();
    let options = TextOutputOptions::new("\n", "\n", text.len() as u64 - 1, 100);
    let error = file.text_to(&mut bytes, options).unwrap_err();
    assert!(error.limit().is_some());
    assert!(bytes.is_empty());
}

#[test]
fn header_and_footer_queries_propagate_aggregate_text_limits() {
    let edited = read("pages/basic.pages")
        .set(
            "/section[1]/header[1]",
            props! {litchi_ops::Key::wire("text")=>"h".repeat(4096)},
        )
        .unwrap();
    let options = litchi_ops::OpenOptions::new().pages_options(
        litchi_pages::OpenOptions::new().semantic_limits(
            litchi_pages::SemanticLimits::builder()
                .max_text_bytes(1024)
                .unwrap()
                .build()
                .unwrap(),
        ),
    );
    let file = litchi_ops::open_bytes_with(edited.to_bytes().unwrap(), &options).unwrap();
    for query in ["header", "footer", "section > header", "*"] {
        let Err(error) = file.query(query) else {
            panic!("query {query} must report the header projection limit");
        };
        assert_eq!(error.code(), Code::LimitExceeded);
    }
    assert_eq!(
        file.get("/section[1]/header[1]").err().unwrap().code(),
        Code::LimitExceeded
    );
    assert!(file.query("section").is_ok());
}
