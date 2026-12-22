//! Unified writes of OpenDocument spreadsheets: cells,
//! ranges, merges, sheets, rows, named ranges, annotations, metadata,
//! batches, creation and atomic save, each read back through the unified
//! reads and the leaf.

#![cfg(feature = "ods")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::view::Mode;
use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, Placement, SaveTo, props};

/// Unwrap with the whole error chain in the panic message.
trait Must<T> {
    fn must(self) -> T;
}

impl<T> Must<T> for litchi_ops::Result<T> {
    fn must(self) -> T {
        match self {
            Ok(value) => value,
            Err(error) => {
                let mut message = error.to_string();
                let mut source = std::error::Error::source(&error);
                while let Some(cause) = source {
                    message.push_str(" <- ");
                    message.push_str(&cause.to_string());
                    source = cause.source();
                }
                panic!("{message}")
            },
        }
    }
}

fn fixture(relative: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

fn open_bytes(relative: &str) -> File {
    litchi_ops::open_bytes(std::fs::read(fixture(relative)).expect("read")).expect("open bytes")
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .expect("node")
        .view()
        .text()
        .must()
        .map(|text| text.into_owned())
        .unwrap_or_default()
}

fn json(file: &File, path: &str) -> serde_json::Value {
    serde_json::to_value(file.get(path).expect("node").view()).unwrap()
}

/// Reopen the published bytes through the unified opener and the leaf.
fn reopen(file: &File) -> File {
    let bytes = file.to_bytes().expect("publish");
    litchi_ods::Package::from_bytes(&bytes).expect("leaf reopens the package");
    litchi_ops::open_bytes(bytes).expect("unified reopen")
}

#[test]
fn cell_values_formulas_and_clears_round_trip() {
    let original = open_bytes("odf/corpus/calc-two-sheets.ods");
    let before = original.to_bytes().must();
    let file = original
        .set(
            "/sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "Renamed" },
        )
        .must()
        .set(
            "/sheet1/B2",
            props! { litchi_ops::Key::wire("value") => 42 },
        )
        .must()
        .set(
            "/sheet1/C2",
            props! { litchi_ops::Key::wire("value") => true },
        )
        .must()
        .set(
            "/sheet1/E5",
            props! { litchi_ops::Key::wire("text") => "new cell" },
        )
        .must()
        .set(
            "/sheet1/D2",
            props! { litchi_ops::Key::wire("formula") => "SUM([.A2:.C2])" },
        )
        .must()
        .set(
            "/sheet1/A3",
            props! { litchi_ops::Key::wire("clear") => true },
        )
        .must();
    // The source handle is unchanged.
    assert_eq!(original.to_bytes().must(), before);
    let file = reopen(&file);
    assert_eq!(text(&file, "/sheet1/A1"), "Renamed");
    assert_eq!(text(&file, "/sheet1/B2"), "42");
    assert_eq!(json(&file, "/sheet1/B2")["format"]["type"], "Number");
    assert_eq!(json(&file, "/sheet1/C2")["format"]["type"], "Boolean");
    assert_eq!(text(&file, "/sheet1/E5"), "new cell");
    assert_eq!(
        json(&file, "/sheet1/D2")["format"]["formula"],
        "of:=SUM([.A2:.C2])"
    );
    assert_eq!(json(&file, "/sheet1/A3")["format"]["empty"], true);
    // A literal value replaces a formula.
    let file = file
        .set("/sheet1/D2", props! { litchi_ops::Key::wire("value") => 7 })
        .must();
    assert!(json(&file, "/sheet1/D2")["format"].get("formula").is_none());
    // The second sheet is untouched.
    assert_eq!(text(&file, "/sheet2/B3"), "1");
}

#[test]
fn an_unchanged_set_is_an_exact_no_op() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let before = file.to_bytes().must();
    let same = file
        .set(
            "/sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "col A" },
        )
        .must();
    assert_eq!(same.to_bytes().must(), before);
    let commit = file
        .edit(|tx| tx.set("/sheet1/A2", props! { litchi_ops::Key::wire("value") => 1 }))
        .must();
    assert!(!commit.diagnostics().changed());
    assert_eq!(commit.file().to_bytes().must(), before);
}

#[test]
fn ranges_broadcast_and_merge() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let file = file
        .set(
            "/sheet1/F1:G2",
            props! { litchi_ops::Key::wire("value") => "x" },
        )
        .must();
    assert_eq!(text(&file, "/sheet1/G2"), "x");
    let merged = file
        .set(
            "/sheet1/F1:G2",
            props! { litchi_ops::Key::wire("merge") => true },
        )
        .must();
    let merged = reopen(&merged);
    assert_eq!(json(&merged, "/sheet1/F1")["format"]["merge"], "F1:G2");
    assert_eq!(json(&merged, "/sheet1/F1:G2")["format"]["merge"], true);
    assert_eq!(merged.query("mergeCell").must().count(), 1);
    let unmerged = merged.remove("/sheet1/mergeCell[1]").must();
    assert_eq!(unmerged.query("mergeCell").must().count(), 0);
}

#[test]
fn styles_apply_by_name_and_unknown_styles_are_refused() {
    let file = open_bytes("odf/corpus/calc-cell-styles.ods");
    let styled = file
        .set(
            "/Sheet1/D3",
            props! { litchi_ops::Key::wire("style") => "ce1" },
        )
        .must();
    let styled = reopen(&styled);
    assert_eq!(
        styled
            .get("/Sheet1/D3")
            .must()
            .view()
            .style()
            .must()
            .as_deref(),
        Some("ce1")
    );
    let error = file
        .set(
            "/Sheet1/D3",
            props! { litchi_ops::Key::wire("style") => "no-such-style" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("style"));
    let bold = file
        .set(
            "/Sheet1/B2",
            props! { litchi_ops::Key::wire("font.bold")=>true },
        )
        .must();
    let bold = reopen(&bold);
    assert_eq!(json(&bold, "/Sheet1/B2")["format"]["fill"], "#2A6099");
    assert_eq!(json(&bold, "/Sheet1/B2")["format"]["font.bold"], true);
    assert!(json(&bold, "/Sheet1/A2")["format"]["font.bold"].is_null());
    let error = file
        .set(
            "/Sheet1/D3",
            props! { litchi_ops::Key::wire("font.missing") => true },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn cells_and_ranges_are_removed_in_place() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let removed = file.remove("/sheet1/A1:B2").must();
    let removed = reopen(&removed);
    assert_eq!(text(&removed, "/sheet1/A1"), "");
    assert_eq!(text(&removed, "/sheet1/C1"), "col C");
    assert_eq!(removed.query("cell").must().count(), 12);
    // Removing an absent cell is an exact no-op.
    let bytes = file.to_bytes().must();
    assert_eq!(file.remove("/sheet1/Z9").must().to_bytes().must(), bytes);
}

#[test]
fn sheets_are_added_renamed_moved_swapped_and_removed() {
    // A LibreOffice workbook: sheets are appended and removed by exact
    // table-fragment splices.
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let added = file
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Extra"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[3]");
    let file = reopen(&added.file);
    assert_eq!(
        file.workbook().must().worksheet_names().must(),
        ["sheet1", "sheet2", "Extra"]
    );
    let file = file
        .set(
            "/Extra/A1",
            props! { litchi_ops::Key::wire("value") => "hi" },
        )
        .must();
    assert_eq!(text(&file, "/Extra/A1"), "hi");
    let error = file
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "SHEET1"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::DuplicateName);
    // Its RDF metadata and view settings are order and name owners the
    // leaf's copy and move refuse to rewrite: typed refusals.
    let error = file
        .set(
            "/Extra",
            props! { litchi_ops::Key::wire("name") => "Renamed" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let file = reopen(&file.remove("/Extra").must());
    assert_eq!(
        file.workbook().must().worksheet_names().must(),
        ["sheet1", "sheet2"]
    );

    // A created workbook has no such owners.
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Extra"),
        )
        .must()
        .file
        .add("/", NewNode::wire("sheet"))
        .must()
        .file;
    assert_eq!(
        file.workbook().must().worksheet_names().must(),
        ["Sheet1", "Extra", "Sheet3"]
    );
    let file = file
        .set(
            "/Extra/A1",
            props! { litchi_ops::Key::wire("value") => "hi" },
        )
        .must()
        .set(
            "/Extra",
            props! { litchi_ops::Key::wire("name") => "Renamed" },
        )
        .must();
    assert_eq!(text(&file, "/Renamed/A1"), "hi");
    let file = file.move_to("/Renamed", Placement::Start).must();
    assert_eq!(
        file.workbook().must().worksheet_names().must(),
        ["Renamed", "Sheet1", "Sheet3"]
    );
    let file = file.swap("/sheet[1]", "/sheet[3]").must();
    assert_eq!(
        file.workbook().must().worksheet_names().must(),
        ["Sheet3", "Sheet1", "Renamed"]
    );
    let file = reopen(&file);
    assert_eq!(text(&file, "/Renamed/A1"), "hi");
}

#[test]
fn rows_are_inserted_moved_and_removed() {
    // LibreOffice files carry view settings (`settings.xml`) that name row
    // positions; the leaf's logical row editor refuses to shift rows under
    // them, a typed refusal.
    let producer = open_bytes("odf/corpus/calc-two-sheets.ods");
    let error = producer.remove("/sheet1/row[2]").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);

    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .set(
            "/Sheet1/A1:A3",
            props! { litchi_ops::Key::wire("value") => 0 },
        )
        .must()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "col A" },
        )
        .must()
        .set("/Sheet1/A2", props! { litchi_ops::Key::wire("value") => 1 })
        .must()
        .set(
            "/Sheet1/A3",
            props! { litchi_ops::Key::wire("value") => "a text" },
        )
        .must();
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("row").at(Placement::Position(litchi_core::Position::new(1))),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/row[2]");
    let file = reopen(&added.file);
    assert_eq!(text(&file, "/Sheet1/A3"), "1");
    let file = file.remove("/Sheet1/row[2]").must();
    assert_eq!(text(&file, "/Sheet1/A2"), "1");
    let moved = file.move_to("/Sheet1/row[1]", Placement::End).must();
    assert_eq!(text(&moved, "/Sheet1/A3"), "col A");
}

#[test]
fn named_ranges_are_added_set_and_removed() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let added = file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(litchi_ops::Key::wire("name"), "Totals")
                .prop(litchi_ops::Key::wire("ref"), "sheet1!$A$1:$C$2"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/namedrange[1]");
    let file = reopen(&added.file);
    assert_eq!(
        json(&file, "/namedrange[Totals]")["format"]["ref"],
        "$sheet1.$A$1:.$C$2"
    );
    let file = file
        .set(
            "/namedrange[1]",
            props! { litchi_ops::Key::wire("ref") => "$sheet1.$B$2" },
        )
        .must();
    assert_eq!(text(&file, "/namedrange[1]"), "$sheet1.$B$2");
    let file = file.remove("/namedrange[1]").must();
    assert_eq!(file.query("namedrange").must().count(), 0);
}

#[test]
fn annotations_are_added_set_and_removed() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let added = file
        .add(
            "/sheet1/B2",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("text"), "check this")
                .prop(litchi_ops::Key::wire("author"), "Reviewer"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/comment[1]");
    let file = reopen(&added.file);
    let comment = json(&file, "/sheet1/comment[1]");
    assert_eq!(comment["format"]["ref"], "B2");
    assert_eq!(comment["format"]["author"], "Reviewer");
    assert_eq!(comment["text"], "check this");
    let second = file
        .add(
            "/sheet2",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("ref"), "C3")
                .prop(litchi_ops::Key::wire("text"), "two"),
        )
        .must();
    assert_eq!(second.path.to_string(), "/sheet[2]/comment[1]");
    let file = second
        .file
        .set(
            "/sheet1/comment[1]",
            props! { litchi_ops::Key::wire("text") => "done" },
        )
        .must();
    assert_eq!(text(&file, "/sheet1/comment[1]"), "done");
    let file = file.remove("/sheet1/comment[1]").must();
    assert_eq!(file.query("comment").must().count(), 1);
}

#[test]
fn metadata_is_set_through_meta_xml() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let file = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => "Budget", litchi_ops::Key::wire("author") => "Ada", litchi_ops::Key::wire("keywords") => "q3" },
        )
        .must();
    let file = reopen(&file);
    let metadata = file.metadata().must().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Budget"));
    assert_eq!(metadata.author.as_deref(), Some("Ada"));
    assert_eq!(json(&file, "/")["format"]["title"], "Budget");
    // The metadata family also writes lastModifiedBy and
    // language; producer-maintained dates stay refused.
    let file = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("lastModifiedBy") => "Bea", litchi_ops::Key::wire("language") => "en-GB" },
        )
        .must();
    let metadata = reopen(&file).metadata().must().unwrap();
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Bea"));
    // `File::metadata()` does not report `dc:language` (the shared ODF
    // conversion omits it): check the written part.
    let meta = litchi_odf_common::OwnedPackage::from_bytes(file.to_bytes().must())
        .unwrap()
        .get_file("meta.xml")
        .unwrap();
    assert!(String::from_utf8_lossy(&meta).contains(">en-GB</dc:language>"));
    assert_eq!(metadata.author.as_deref(), Some("Ada"));
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("created") => "2020-01-01T00:00:00Z" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(error.property_wire(), Some("created"));
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("nonsense") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn creation_authors_one_sheet_and_saves_atomically() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    assert_eq!(file.workbook().must().worksheet_names().must(), ["Sheet1"]);
    let file = file
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "hello" },
        )
        .must();
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("created.ods");
    let saved = file.save_as(&path).must();
    assert_eq!(saved.path, path);
    let reopened = litchi_ops::open(&path).must();
    assert_eq!(text(&reopened, "/Sheet1/A1"), "hello");
    // Path-opened handles save back to their origin.
    let edited = reopened
        .set("/Sheet1/A2", props! { litchi_ops::Key::wire("value") => 2 })
        .must();
    edited.save().must();
    assert_eq!(text(&litchi_ops::open(&path).must(), "/Sheet1/A2"), "2");
    assert_eq!(std::fs::read_dir(directory.path()).unwrap().count(), 1);
    // Overwrite refusal leaves the destination unchanged.
    let options = litchi_ops::SaveOptions::new().overwrite(litchi_ops::Overwrite::Refuse);
    let before = std::fs::read(&path).unwrap();
    assert!(edited.save_with(SaveTo::Path(&path), &options).is_err());
    assert_eq!(std::fs::read(&path).unwrap(), before);

    let metadata = litchi_core::Metadata {
        title: Some("Fresh".to_owned()),
        ..litchi_core::Metadata::default()
    };
    let created = litchi_ops::create_with(
        FileFormat::Ods,
        &litchi_ops::CreateOptions::new().metadata(metadata),
    )
    .must();
    assert_eq!(
        created.metadata().must().unwrap().title.as_deref(),
        Some("Fresh")
    );
    assert_eq!(
        litchi_ops::create(FileFormat::Ods).must().to_bytes().must(),
        litchi_ops::create(FileFormat::Ods).must().to_bytes().must()
    );
}

#[test]
fn batches_coalesce_cell_sets_into_one_leaf_commit() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let commit = file
        .edit(|tx| {
            for row in 1..=200 {
                tx.set(
                    format!("/sheet1/H{row}").as_str(),
                    props! { litchi_ops::Key::wire("value") => row },
                )?;
            }
            Ok(())
        })
        .must();
    assert_eq!(commit.diagnostics().operations(), 200);
    assert_eq!(commit.diagnostics().commits(), 1);
    let edited = reopen(commit.file());
    assert_eq!(text(&edited, "/sheet1/H200"), "200");
    // The reversible patch restores the input exactly.
    let restored = commit.patch().inverse().apply(commit.file()).must();
    assert_eq!(restored.to_bytes().must(), file.to_bytes().must());

    // A repeated coordinate closes the run and observes the earlier value.
    let commit = file
        .edit(|tx| {
            tx.set("/sheet1/H1", props! { litchi_ops::Key::wire("value") => 1 })?;
            tx.set(
                "/sheet1/H1",
                props! { litchi_ops::Key::wire("formula") => "[.A2]*2" },
            )?;
            tx.set("/sheet1/H2", props! { litchi_ops::Key::wire("value") => 3 })?;
            Ok(())
        })
        .must();
    assert_eq!(commit.diagnostics().commits(), 2);
    let edited = commit.file();
    assert_eq!(
        json(edited, "/sheet1/H1")["format"]["formula"],
        "of:=[.A2]*2"
    );
    assert_eq!(text(edited, "/sheet1/H1"), "1");
}

#[test]
fn atomic_batches_leave_the_input_untouched_on_failure() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let before = file.to_bytes().must();
    let set = |path: &'static str, props: litchi_ops::Props<'static>| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        item
    };
    let items = vec![
        set(
            "/sheet1/A1",
            litchi_ops::Props::new().with(litchi_ops::Key::wire("value"), "changed"),
        ),
        set(
            "/sheet1/A2",
            litchi_ops::Props::new().with(litchi_ops::Key::wire("style"), "missing-style"),
        ),
    ];
    let error = file.batch(items.clone(), BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(file.to_bytes().must(), before);
    let report = file.batch(items, BatchMode::BestEffort).must();
    assert_eq!(text(report.file(), "/sheet1/A1"), "changed");
}

#[test]
fn flat_spreadsheets_write_through_their_projection() {
    // A flat spreadsheet edits its packaged projection and
    // republishes the edit into its flat bytes. A rich-text cell the leaf
    // would flatten is refused, as in a packaged spreadsheet.
    let source = std::fs::read(fixture("odf/ods/rich-text-hyperlinks.fods")).unwrap();
    let file = litchi_ops::open(fixture("odf/ods/rich-text-hyperlinks.fods")).must();
    let error = file
        .set(
            "/sheet[1]/A1",
            props! { litchi_ops::Key::wire("value") => 1 },
        )
        .unwrap_err();
    assert_ne!(error.code(), Code::InternalError);
    assert_eq!(file.to_bytes().must(), source);
    assert!(
        file.capabilities()
            .verb(litchi_ops::capabilities::Verb::Set)
            .is_supported()
    );
    let edited = file
        .set(
            "/sheet[1]/D9",
            props! { litchi_ops::Key::wire("value") => 7 },
        )
        .must();
    let reopened = litchi_ops::open_bytes(edited.to_bytes().must()).must();
    assert_eq!(text(&reopened, "/sheet[1]/D9"), "7");
}

#[test]
fn source_backed_handles_edit_and_fence_changes() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("source.ods");
    std::fs::copy(fixture("odf/corpus/calc-formulas.ods"), &path).unwrap();
    let file = litchi_ops::open(&path).must();
    let edited = file
        .set("/Sheet1/B1", props! { litchi_ops::Key::wire("value") => 9 })
        .must();
    assert_eq!(text(&edited, "/Sheet1/B1"), "9");
    assert_eq!(text(&edited, "/Sheet1/A4"), "7");
    // A changed source is refused before any edit.
    let mut bytes = std::fs::read(&path).unwrap();
    bytes.extend_from_slice(b"tail");
    std::fs::write(&path, bytes).unwrap();
    let error = file
        .set("/Sheet1/B2", props! { litchi_ops::Key::wire("value") => 1 })
        .unwrap_err();
    assert_eq!(error.code(), Code::IoError);
}

#[test]
fn views_reflect_writes() {
    let file = open_bytes("odf/corpus/calc-two-sheets.ods")
        .set(
            "/sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "Head" },
        )
        .must();
    assert!(file.view(Mode::Text).must().contains("A1=Head"));
}

/// The published flat XML or packaged `content.xml` of `file`.
fn content_xml(file: &File) -> String {
    use std::io::Read as _;
    let bytes = file.to_bytes().must();
    if !bytes.starts_with(b"PK") {
        return String::from_utf8(bytes).expect("flat XML");
    }
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("a package");
    let mut xml = String::new();
    archive
        .by_name("content.xml")
        .expect("content.xml")
        .read_to_string(&mut xml)
        .expect("UTF-8 content");
    xml
}

#[test]
fn cell_paragraphs_survive_an_edit_and_line_breaks_author_paragraphs() {
    // Each line break of authored text starts a paragraph.
    let authored = litchi_ops::create(FileFormat::Ods)
        .must()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "first\n\nthird\n" },
        )
        .must();
    assert!(content_xml(&authored).contains(
        "<text:p>first</text:p><text:p></text:p><text:p>third</text:p><text:p></text:p>"
    ));
    let bytes = authored.to_bytes().must();
    for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
        let original = litchi_ops::open_bytes_with(
            bytes.clone(),
            &litchi_ops::OpenOptions::new().source_mode(mode),
        )
        .must();
        assert_eq!(text(&original, "/Sheet1/A1"), "first\n\nthird\n");
        // The edit rewrites the row that holds the multi-paragraph cell.
        let file = original
            .set(
                "/Sheet1/B1",
                props! { litchi_ops::Key::wire("value") => "one\ntwo" },
            )
            .must();
        let xml = content_xml(&file);
        assert!(
            xml.contains(
                "<text:p>first</text:p><text:p></text:p><text:p>third</text:p><text:p></text:p>"
            ),
            "{mode:?}: the paragraphs of a cell in the edited row are kept"
        );
        assert!(
            xml.contains("<text:p>one</text:p><text:p>two</text:p>"),
            "{mode:?}: the edited cell starts a paragraph at its line break"
        );
        let reopened = reopen(&file);
        assert_eq!(text(&reopened, "/Sheet1/A1"), "first\n\nthird\n");
        assert_eq!(text(&reopened, "/Sheet1/B1"), "one\ntwo");
    }
}

#[test]
fn calculation_settings_keep_unrelated_fields_and_round_trip() {
    use litchi_ops::Key;
    let file = open_bytes("odf/corpus/calc-two-sheets.ods");
    let edited = file
        .set(
            "/",
            props! {
                Key::wire("calc.iterate") => true,
                Key::wire("calc.iterateCount") => 32,
                Key::wire("calc.iterateDelta") => 0.002,
                Key::wire("calc.fullPrecision") => false,
                Key::wire("calc.caseSensitive") => true,
                Key::wire("workbook.date1904") => true,
            },
        )
        .must();
    let edited = reopen(&edited);
    let root = &json(&edited, "/")["format"];
    assert_eq!(root["calc.iterate"], true);
    assert_eq!(root["calc.iterateCount"], 32);
    assert_eq!(root["calc.iterateDelta"], 0.002);
    assert_eq!(root["calc.fullPrecision"], false);
    assert_eq!(root["calc.caseSensitive"], true);
    assert_eq!(root["workbook.date1904"], true);
    assert_eq!(root["calc.nullDate"], "1904-01-01");
    let leaf = litchi_ods::Package::from_bytes(&edited.to_bytes().must())
        .unwrap()
        .workbook()
        .unwrap();
    let settings = leaf.settings().unwrap();
    assert_eq!(settings.precision_as_shown, Some(true));
    assert_eq!(settings.use_wildcards, Some(true));
    assert!(json(&file, "/")["format"]["calc.iterate"].is_null());
    let changed = edited
        .set("/", props! { Key::wire("calc.nullDate") => "1900-01-01" })
        .must();
    assert_eq!(
        json(&reopen(&changed), "/")["format"]["workbook.date1904"],
        false
    );
    assert_eq!(
        edited
            .set("/", props! { Key::wire("calc.iterate") => true })
            .must()
            .to_bytes()
            .must(),
        edited.to_bytes().must()
    );
}

#[test]
fn invalid_calculation_settings_do_not_publish() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods).must();
    let bytes = file.to_bytes().must();
    for (key, value) in [
        ("calc.iterateCount", "0"),
        ("calc.iterateDelta", "-1"),
        ("calc.nullDate", "2025-02-29"),
    ] {
        let error = file
            .set(
                "/",
                props! { Key::wire("calc.iterate") => true, Key::wire(key) => value },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
    }
    assert_eq!(file.to_bytes().must(), bytes);
    let file = file
        .set(
            "/",
            props! {Key::wire("title") => "ODS", Key::wire("author") => "Ada"},
        )
        .must();
    assert_eq!(json(&reopen(&file), "/")["format"]["title"], "ODS");
}

#[test]
fn calc_view_uses_sheet_names_and_survives_calculation_changes() {
    use litchi_ops::Key;
    let path = fixture("odf/corpus/calc-two-sheets.ods");
    let source = litchi_ops::open(&path).must();
    let edited = reopen(
        &source
            .set("/", props! { Key::wire("calc.fullPrecision") => true })
            .must(),
    );
    for file in [&source, &edited] {
        assert_eq!(json(file, "/")["format"]["activeTab"], 1);
        let sheet = &json(file, "/sheet1")["format"];
        assert_eq!(sheet["zoom"], 83);
        assert!(sheet["gridlines"].is_null());
        assert!(sheet["headings"].is_null());
        assert!(sheet["freeze"].is_null());
    }
}

#[test]
fn add_cell_uses_an_a1_reference_and_the_cell_setters() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods).must();
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "b2")
                .prop(Key::wire("value"), 8)
                .prop(Key::wire("formula"), "4+4"),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/B2");
    let cell = &json(&reopen(&added.file), "/Sheet1/B2")["format"];
    assert_eq!(cell["formula"], "of:=4+4");
    assert_eq!(cell["value"], 8.0);
    for bad in ["", "A0", "XFE1", "A1:B2"] {
        let e = file
            .add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), bad)
                    .prop(Key::wire("value"), 42),
            )
            .unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue);
    }
}

#[test]
fn automatic_styles_are_shared_and_edits_leave_other_cells_alone() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods).must();
    let format = || {
        props! {
            Key::wire("font.name") => "Liberation Sans",
            Key::wire("font.bold") => true,
            Key::wire("font.size") => "14pt",
            Key::wire("font.color") => "#003366",
            Key::wire("fill") => "#FFEEDD",
            Key::wire("alignment.wrapText") => true,
        }
    };
    let file = file
        .set("/Sheet1/A1:B1", format())
        .must()
        .set("/Sheet1/C1", format())
        .must();
    let file = reopen(&file);
    let style = |path: &str| {
        file.get(path)
            .must()
            .view()
            .style()
            .must()
            .unwrap()
            .into_owned()
    };
    assert_eq!(style("/Sheet1/A1"), style("/Sheet1/C1"));
    let original = file.to_bytes().must();
    assert_eq!(
        file.set("/Sheet1/A1", format()).must().to_bytes().must(),
        original
    );
    let edited = file
        .set(
            "/Sheet1/B1",
            props! {Key::wire("font.italic")=>true,Key::wire("value")=>"text"},
        )
        .must();
    let edited = reopen(&edited);
    let cell = &json(&edited, "/Sheet1/B1")["format"];
    assert_eq!(cell["font.bold"], true);
    assert_eq!(cell["font.italic"], true);
    assert_eq!(cell["font.name"], "Liberation Sans");
    assert_eq!(cell["font.color"], "#003366");
    assert_eq!(cell["fill"], "#FFEEDD");
    assert_eq!(cell["alignment.wrapText"], true);
    assert_eq!(cell["font.size"], "14pt");
    assert!(json(&edited, "/Sheet1/A1")["format"]["font.italic"].is_null());
}

#[test]
fn direct_format_keeps_column_number_format_and_padding() {
    use litchi_ops::Key;
    let file = open_bytes("libreoffice-core/sc/qa/unit/data/ods/formats.ods");
    let edited = reopen(
        &file
            .set("/Sheet1/A1", props! {Key::wire("font.bold") => true})
            .must(),
    );
    assert_eq!(text(&edited, "/Sheet1/A1"), "2,00");
    let package = litchi_ods::Package::from_bytes(&edited.to_bytes().must()).unwrap();
    let book = package.workbook().unwrap();
    let name = book.sheets()[0]
        .cell(0, 0)
        .unwrap()
        .style_name
        .as_deref()
        .unwrap();
    let style = package.effective_cell_style(name).unwrap();
    assert_eq!(style.data_style.as_deref(), Some("N2"));
    assert_eq!(style.lineage, ["Default", name]);
    assert_eq!(style.text.bold, Some(true));
    let xml = book.content_xml();
    let definition = xml
        .split_once(&format!("style:name=\"{name}\""))
        .unwrap()
        .1
        .split_once("</style:style>")
        .unwrap()
        .0;
    assert_eq!(definition.matches("fo:padding-").count(), 4);
}

#[test]
fn row_and_column_defaults_are_read_and_preserved_by_formatting() {
    use litchi_ops::Key;
    let xml = concat!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>"#,
        r##"<style:style style:name="Col" style:family="table-cell"><style:table-cell-properties fo:background-color="#11aa33"/></style:style>"##,
        r#"<style:style style:name="Row" style:family="table-cell"><style:text-properties fo:font-style="italic"/></style:style>"#,
        r#"<style:style style:name="Other" style:family="table-cell"><style:text-properties fo:font-weight="700" fo:font-size="0.5in"/></style:style>"#,
        r#"</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">"#,
        r#"<table:table-column table:number-columns-repeated="3" table:default-cell-style-name="Col"/>"#,
        r#"<table:table-row><table:table-cell table:number-columns-repeated="3"/></table:table-row>"#,
        r#"<table:table-row table:default-cell-style-name="Row"><table:table-cell/><table:table-cell table:style-name="Other"/></table:table-row>"#,
        r#"</table:table></office:spreadsheet></office:body></office:document-content>"#,
    );
    let package = litchi_ods::Builder::new().content_xml(xml).build().unwrap();
    let file = litchi_ops::open_bytes(package.as_bytes().to_vec()).must();
    assert_eq!(json(&file, "/S/C1")["format"]["fill"], "#11AA33");
    assert_eq!(json(&file, "/S/A2")["format"]["font.italic"], true);
    assert!(json(&file, "/S/A2")["format"]["fill"].is_null());
    assert_eq!(json(&file, "/S/B2")["format"]["font.bold"], true);
    assert_eq!(json(&file, "/S/B2")["format"]["font.size"], "36pt");
    assert_eq!(
        file.set("/S/B2", props! {Key::wire("font.italic")=>true})
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    let file = file
        .set("/S/C1", props! {Key::wire("font.bold")=>true})
        .must()
        .set("/S/A2", props! {Key::wire("font.bold")=>true})
        .must();
    let file = reopen(&file);
    assert_eq!(json(&file, "/S/C1")["format"]["fill"], "#11AA33");
    assert_eq!(json(&file, "/S/A2")["format"]["font.italic"], true);
    assert!(json(&file, "/S/A1")["format"]["font.bold"].is_null());
}

#[test]
fn transparent_fills_are_explicit_and_alpha_is_never_dropped() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods).must();
    let file = file
        .set("/Sheet1/A1", props! {Key::wire("fill")=>"transparent"})
        .must();
    let package = litchi_ods::Package::from_bytes(&file.to_bytes().must()).unwrap();
    assert!(
        package
            .workbook()
            .unwrap()
            .content_xml()
            .contains(r#"fo:background-color="transparent""#)
    );
    assert_eq!(
        json(&reopen(&file), "/Sheet1/A1")["format"]["fill"],
        "#00000000"
    );
    for (key, color) in [
        ("fill", "#FF000080"),
        ("font.color", "#FF000080"),
        ("font.color", "transparent"),
    ] {
        let err = file
            .set("/Sheet1/B2", props! {Key::wire(key)=>color})
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn add_never_replaces_an_occupied_cell() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .set("/Sheet1/A1", props! {Key::wire("value")=>0})
        .must()
        .set("/Sheet1/B1", props! {Key::wire("formula")=>"1+2"})
        .must()
        .set("/Sheet1/C1", props! {Key::wire("font.bold")=>true})
        .must()
        .add(
            "/Sheet1/C1",
            NewNode::wire("comment").prop(Key::wire("text"), "note"),
        )
        .must()
        .file;
    for name in ["A1", "B1", "C1"] {
        let err = file
            .add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), name)
                    .prop(Key::wire("value"), "lost"),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidArgument);
        assert_eq!(err.suggestion(), Some("set the cell's properties instead"));
    }
}

#[test]
fn flat_view_and_calculation_write_report_their_actual_support() {
    use litchi_ops::Key;
    let lo = open_bytes("odfdo/tests/samples/test_flat_lo.fods");
    assert_eq!(json(&lo, "/")["format"]["activeTab"], 1);
    for file in [
        lo,
        open_bytes("odf/ods/grid-padding.fods"),
        open_bytes("libreoffice-core/sc/qa/unit/data/functions/text/fods/encodeurl.fods"),
    ] {
        let error = file
            .set("/", props! {Key::wire("calc.caseSensitive")=>false})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
}

#[test]
fn named_styles_are_preserved_as_parents() {
    use litchi_ops::Key;
    let file = open_bytes("odf/corpus/calc-two-sheets.ods")
        .set("/sheet1/A1", props! { Key::wire("style") => "Heading" })
        .must();
    let file = reopen(
        &file
            .set(
                "/sheet1/A1:B1",
                props! {
                    Key::wire("style") => "Heading",
                    Key::wire("fill") => "#336699",
                },
            )
            .must(),
    );
    let cell = &json(&file, "/sheet1/B1")["format"];
    assert_eq!(cell["fill"], "#336699");
    assert_eq!(cell["font.bold"], true);
    assert_eq!(cell["font.size"], "24pt");
    let file = file
        .set("/sheet1/Z10", props! {Key::wire("font.italic") => true})
        .must();
    let package = litchi_ods::Package::from_bytes(&file.to_bytes().must()).unwrap();
    let book = package.workbook().unwrap();
    for (r, c, expected) in [(0, 0, "Heading"), (0, 1, "Heading"), (9, 25, "Default")] {
        let name = book.sheets()[0]
            .cell(r, c)
            .unwrap()
            .style_name
            .as_deref()
            .unwrap();
        let lineage = package.effective_cell_style(name).unwrap().lineage;
        assert_eq!(lineage.last().unwrap(), name);
        assert_eq!(lineage[lineage.len() - 2], expected);
    }
}

#[test]
fn layout_preserves_shared_styles_and_splits_only_the_target_run() {
    use litchi_ops::Key;
    let xml = concat!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>"#,
        r#"<style:style style:name="Col" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"<style:style style:name="Row" style:family="table-cell"><style:text-properties fo:font-style="italic"/></style:style>"#,
        r#"<style:style style:name="r" style:family="table-row"><style:table-row-properties style:row-height="12pt" fo:break-before="page"/></style:style>"#,
        r#"</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">"#,
        r#"<table:table-column table:number-columns-repeated="5"/><table:table-row table:number-rows-repeated="5" table:style-name="r"><table:table-cell office:value-type="float" office:value="7"/></table:table-row>"#,
        r#"</table:table></office:spreadsheet></office:body></office:document-content>"#,
    );
    let package = litchi_ods::Builder::new().content_xml(xml).build().unwrap();
    let file = litchi_ops::open_bytes(package.as_bytes().to_vec())
        .must()
        .set(
            "/S/row[3]",
            props! {
                Key::wire("height") => "24pt",
                Key::wire("hidden") => true,
                Key::wire("style") => "Row",
            },
        )
        .must()
        .set(
            "/S/col[C]",
            props! {
                Key::wire("width") => "72pt",
                Key::wire("hidden") => true,
                Key::wire("style") => "Col",
            },
        )
        .must()
        .set("/S/row[4]", props! { Key::wire("height") => "24pt" })
        .must();
    let file = reopen(&file);
    assert_eq!(file.query("row[hidden=true]").must().count(), 1);
    assert_eq!(file.query("row[height>15]").must().count(), 2);
    assert!(
        file.set("/S/col[B]", props! {Key::wire("style") => "Missing"})
            .is_err()
    );
    let row = &json(&file, "/S/row[3]")["format"];
    assert_eq!(row["height"], "24pt");
    assert_eq!(row["hidden"], true);
    assert_eq!(json(&file, "/S/row[5]")["format"]["height"], "12pt");
    assert_eq!(json(&file, "/S/col[C]")["format"]["width"], "72pt");
    assert_eq!(json(&file, "/S/col[C]")["format"]["hidden"], true);
    assert!(json(&file, "/S/col[D]")["format"]["width"].is_null());
    assert_eq!(json(&file, "/S/C3")["format"]["font.italic"], true);
    assert_eq!(json(&file, "/S/C4")["format"]["font.bold"], true);
    let book = litchi_ods::Package::from_bytes(&file.to_bytes().must())
        .unwrap()
        .workbook()
        .unwrap();
    assert_eq!(
        book.content_xml()
            .matches("fo:break-before=\"page\"")
            .count(),
        2
    );
    assert_eq!(book.content_xml().matches("office:value=\"7\"").count(), 4);
}

#[test]
fn sheet_layout_and_calc_view_round_trip() {
    use litchi_ops::Key;
    let base = open_bytes("odf/corpus/calc-two-sheets.ods");
    let file = base
        .set(
            "/sheet1",
            props! {
                Key::wire("tabColor") => "#5588CC",
                Key::wire("direction") => "rtl",
                Key::wire("hidden") => true,
                Key::wire("printArea") => "A1:D4 E3:F6",
                Key::wire("zoom") => 125,
                Key::wire("freeze") => "C3",
                Key::wire("gridlines") => false,
            },
        )
        .must();
    let file = reopen(&file);
    let sheet = &json(&file, "/sheet1")["format"];
    assert_eq!(sheet["tabColor"], "#5588CC");
    assert_eq!(sheet["direction"], "rtl");
    assert_eq!(sheet["visibility"], "hidden");
    assert_eq!(sheet["zoom"], 125);
    assert_eq!(sheet["freeze"], "C3");
    assert_eq!(sheet["gridlines"], false);
    assert_eq!(sheet["printArea"], "A1:D4 E3:F6");
    assert_eq!(json(&file, "/sheet[2]"), json(&base, "/sheet[2]"));
    let file = reopen(
        &file
            .set(
                "/sheet1",
                props! {
                    Key::wire("freeze") => "none",
                    Key::wire("hidden") => false,
                    Key::wire("printArea") => "none",
                    Key::wire("protect") => true,
                },
            )
            .must(),
    );
    let sheet = &json(&file, "/sheet1")["format"];
    assert!(sheet["freeze"].is_null());
    assert!(sheet["printArea"].is_null());
    assert_eq!(sheet["protect"], true);
    assert!(
        file.set("/sheet1/A1", props! { Key::wire("value") => "no" })
            .is_err()
    );
}

#[test]
fn added_lines_and_new_views_are_addressed_by_logical_position() {
    use litchi_ops::Key;
    let base = litchi_ops::create(FileFormat::Ods).must();
    for (path, key) in [("/Sheet1/col[C]", "width"), ("/Sheet1/row[3]", "height")] {
        let edited = base.set(path, props! {Key::wire(key) => "18pt"}).must();
        assert_eq!(json(&reopen(&edited), path)["format"][key], "18pt");
    }
    let row = base
        .add(
            "/Sheet1",
            NewNode::wire("row")
                .prop(Key::wire("height"), "18pt")
                .prop(Key::wire("hidden"), true),
        )
        .must();
    let path = row.path.to_string();
    let file = row
        .file
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(Key::wire("name"), "North & West")
                .prop(Key::wire("hidden"), true)
                .prop(Key::wire("tabColor"), "#112233"),
        )
        .must()
        .file
        .set(
            "/sheet[2]",
            props! {Key::wire("freeze") => "B2", Key::wire("zoom") => 175},
        )
        .must()
        .set("/Sheet1/col[D]", props! {Key::wire("autofit") => true})
        .must();
    let file = reopen(&file);
    assert_eq!(json(&file, &path)["format"]["height"], "18pt");
    assert_eq!(json(&file, "/sheet[2]")["format"]["tabColor"], "#112233");
    assert_eq!(json(&file, "/sheet[2]")["format"]["freeze"], "B2");
    assert_eq!(json(&file, "/sheet[2]")["format"]["zoom"], 175);
    assert!(json(&file, "/Sheet1")["format"]["freeze"].is_null());
    assert_eq!(json(&file, "/Sheet1/col[D]")["format"]["autofit"], true);
    assert!(json(&file, "/Sheet1/col[C]")["format"]["autofit"].is_null());
    for (key, value) in [("freeze", "XFE1"), ("printArea", "A1:bad"), ("zoom", "401")] {
        assert!(
            file.set("/Sheet1", props! {Key::wire(key) => value})
                .is_err()
        );
    }
}

#[test]
fn cell_decorations_round_trip_through_shared_styles() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .set(
            "/Sheet1/A1:B1",
            props! {
                Key::wire("border")=>"thin",Key::wire("border.color")=>"#345678",
                Key::wire("border.top")=>"double",Key::wire("border.diagonal")=>"medium",
                Key::wire("border.diagonalUp")=>true,Key::wire("border.diagonalDown")=>false,
                Key::wire("border.diagonal.color")=>"#FF0000",
                Key::wire("alignment.horizontal")=>"left",Key::wire("alignment.vertical")=>"center",
                Key::wire("alignment.indent")=>2,Key::wire("alignment.shrinkToFit")=>true,
                Key::wire("alignment.textRotation")=>135,Key::wire("alignment.readingOrder")=>"ltr",
                Key::wire("underline")=>"double",Key::wire("strike")=>true,
                Key::wire("subscript")=>true,Key::wire("locked")=>false,
                Key::wire("numberformat")=>"#,##0.00",
            },
        )
        .must();
    let file = reopen(&file);
    let original = json(&file, "/Sheet1/A1");
    let cell = &original["format"];
    for (key, expected) in [
        ("border.top", "double"),
        ("border.left", "thin"),
        ("border.bottom", "thin"),
        ("border.right", "thin"),
        ("border.diagonal", "medium"),
        ("border.diagonal.color", "#FF0000"),
        ("alignment.horizontal", "left"),
        ("alignment.vertical", "center"),
        ("alignment.readingOrder", "ltr"),
        ("underline", "double"),
        ("numberformat", "#,##0.00"),
    ] {
        assert_eq!(cell[key], expected, "{key}");
    }
    for key in [
        "strike",
        "subscript",
        "border.diagonalUp",
        "alignment.shrinkToFit",
    ] {
        assert_eq!(cell[key], true, "{key}");
    }
    for key in ["protection.locked", "superscript", "border.diagonalDown"] {
        assert_eq!(cell[key], false, "{key}");
    }
    assert_eq!(cell["alignment.indent"], 2);
    assert_eq!(cell["alignment.textRotation"], 135);
    let file = reopen(
        &file
            .set(
                "/Sheet1/B1",
                props! {
                    Key::wire("border.left")=>"dotted", Key::wire("border.color")=>"#ABCDEF",
                    Key::wire("superscript")=>true, Key::wire("font.bold")=>true,
                    Key::wire("numberformat")=>"0.00%",Key::wire("value")=>0.125,
                },
            )
            .must(),
    );
    assert_eq!(original, json(&file, "/Sheet1/A1"));
    let changed = &json(&file, "/Sheet1/B1")["format"];
    assert_eq!(changed["superscript"], true);
    assert_eq!(changed["subscript"], false);
    assert_eq!(changed["border.left"], "dotted");
    assert_eq!(changed["border.top"], "double");
    assert_eq!(changed["numberformat"], "0.00%");
    let xml = litchi_ods::Package::from_bytes(&file.to_bytes().must())
        .unwrap()
        .workbook()
        .unwrap();
    assert!(
        xml.content_xml()
            .contains(r##"fo:border-top="2.25pt double #abcdef""##)
    );
    assert!(xml.content_xml().contains(r#"style:rotation-angle="315""#));
    assert!(xml.content_xml().contains(r#"number:grouping="true""#));
    for (key, value) in [
        ("border", "invisible"),
        ("alignment.textRotation", "181"),
        ("numberformat", "0.0;@"),
        ("underline", "unknown"),
    ] {
        assert_eq!(
            file.set("/Sheet1/A1", props! {Key::wire(key)=>value})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn formatting_splits_repeated_rows_and_cells_without_flattening_spans() {
    use litchi_ops::Key;
    let body = r#"<office:automatic-styles><style:style style:name="Shared" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:font-style="italic"/></style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row table:number-rows-repeated="3"><table:table-cell table:style-name="Shared" table:number-columns-repeated="3" office:value-type="string"><text:p><text:span>one &amp; two</text:span></text:p></table:table-cell><table:table-cell office:value-type='string'><text:p>keep&amp;</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body>"#;
    let ns = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3""#;
    let parent = r#"<office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style></office:styles>"#;
    let flat = format!(
        r#"<office:document {ns} office:mimetype="application/vnd.oasis.opendocument.spreadsheet">{parent}{body}</office:document>"#
    );
    let xml = format!("<office:document-content {ns}>{body}</office:document-content>");
    let styles = format!("<office:document-styles {ns}>{parent}</office:document-styles>");
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    writer.add_file("styles.xml", styles.as_bytes()).unwrap();
    for bytes in [flat.into_bytes(), writer.finish_to_bytes().unwrap()] {
        let file = litchi_ops::open_bytes(bytes)
            .must()
            .set("/S/B2", props! {Key::wire("strike")=>true})
            .must();
        let bytes = file.to_bytes().must();
        let file = litchi_ops::open_bytes(bytes.clone()).must();
        for addr in ["A1", "A2", "B1", "B2", "C2", "B3", "C3"] {
            let cell = &json(&file, &format!("/S/{addr}"))["format"];
            assert_eq!(cell["font.bold"], true);
            assert_eq!(cell["font.italic"], true);
            assert_eq!(cell["strike"] == true, addr == "B2");
        }
        let xml = if bytes.starts_with(b"PK") {
            litchi_ods::Package::from_bytes(&bytes)
                .unwrap()
                .workbook()
                .unwrap()
                .content_xml()
                .to_owned()
        } else {
            String::from_utf8(bytes).unwrap()
        };
        assert_eq!(
            xml.matches("<text:span>one &amp; two</text:span>").count(),
            5
        );
        assert_eq!(
            xml.matches("office:value-type='string'><text:p>keep&amp;")
                .count(),
            3
        );
    }
}

#[test]
fn formatted_cell_add_and_reapplication_use_the_same_style() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("value"), 42)
                .prop(Key::wire("numberformat"), "0.00")
                .prop(Key::wire("border.all"), "thin")
                .prop(Key::wire("locked"), true),
        )
        .must()
        .file;
    let file = reopen(&file);
    let original = file.to_bytes().must();
    let same=file.set("/Sheet1/B2",props!{Key::wire("border")=>"thin",Key::wire("protection.locked")=>true,Key::wire("numberformat")=>"0.00"}).must();
    assert_eq!(same.to_bytes().must(), original);
    let edited = file
        .set(
            "/Sheet1/B2",
            props! {Key::wire("border.top")=>"none",Key::wire("alignment.textRotation")=>35},
        )
        .must();
    let format = &json(&reopen(&edited), "/Sheet1/B2")["format"];
    assert_eq!(format["border.top"], "none");
    assert_eq!(format["border.left"], "thin");
    assert_eq!(format["numberformat"], "0.00");
    assert_eq!(format["alignment.textRotation"], 35);
    assert!(
        file.set(
            "/Sheet1/B2",
            props! {Key::wire("border.color")=>"#11223380"}
        )
        .is_err()
    );
    assert!(
        file.set(
            "/Sheet1/B2",
            props! {Key::wire("subscript")=>true,Key::wire("superscript")=>true}
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().must(), original);
}

fn styled_inputs(styles: &str, rows: &str) -> [Vec<u8>; 2] {
    let ns = concat!(
        r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
        r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
        r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3""#
    );
    let body = format!(
        r#"<office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">{rows}</table:table></office:spreadsheet></office:body>"#
    );
    let content = format!("<office:document-content {ns}>{body}</office:document-content>");
    let flat = format!(
        r#"<office:document {ns} office:mimetype="application/vnd.oasis.opendocument.spreadsheet">{body}</office:document>"#
    );
    let package = litchi_ods::Builder::new()
        .content_xml(content)
        .build()
        .unwrap();
    [package.as_bytes().to_vec(), flat.into_bytes()]
}

#[test]
fn row_rewrites_preserve_xml_references_and_reject_rich_markup() {
    use litchi_ops::Key;
    for (body, plain) in [
        ("&apos;&quot;&lt;&gt;&amp;&#10;&#x1F600;&#13;&amp;lt;", true),
        ("<text:span>don't flatten</text:span>", false),
    ] {
        let row = format!(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>{body}</text:p></table:table-cell><table:table-cell/></table:table-row>"#
        );
        for input in styled_inputs("", &row) {
            let file = litchi_ops::open_bytes(input.clone()).must();
            let edit = file.set(
                "/S/B1",
                props! {Key::wire("value")=>"O'Brien\n\"A & B\"", Key::wire("font.bold")=>true},
            );
            if !plain {
                assert!(edit.is_err());
                assert_eq!(file.to_bytes().must(), input);
                continue;
            }
            let file = edit
                .must()
                .set("/S/A1", props! {Key::wire("font.italic")=>true})
                .must();
            let reopened = litchi_ops::open_bytes(file.to_bytes().must()).must();
            assert_eq!(text(&reopened, "/S/A1"), "'\"<>&\n😀\r&lt;");
            assert_eq!(text(&reopened, "/S/B1"), "O'Brien\n\"A & B\"");
            assert_eq!(json(&reopened, "/S/B1")["format"]["font.bold"], true);
        }
    }
}

#[test]
fn dump_keeps_value_only_groups_and_skips_extended_styles_once_per_sheet() {
    use litchi_ops::Key;
    let styles = concat!(
        r#"<style:style style:name="cell" style:family="table-cell">"#,
        r#"<style:table-cell-properties fo:border="0.74pt solid"/>"#,
        r#"<style:paragraph-properties fo:text-align="center" fo:margin-left="5000pt"/></style:style>"#,
        r#"<style:style style:name="font" style:family="table-cell">"#,
        r##"<style:table-cell-properties fo:background-color="#aabbcc" fo:wrap-option="wrap"/>"##,
        r#"<style:text-properties fo:font-weight="bold" style:text-line-through-style="solid"/></style:style>"#
    );
    let rows = concat!(
        r#"<table:table-row table:number-rows-repeated="3000">"#,
        r#"<table:table-cell table:style-name="cell" office:value-type="string"><text:p>row</text:p></table:table-cell>"#,
        r#"<table:table-cell table:style-name="cell"/></table:table-row>"#,
        r#"<table:table-row><table:table-cell office:value-type="string"><text:p>O&apos;Brien</text:p></table:table-cell>"#,
        r#"<table:table-cell table:style-name="font" office:value-type="string"><text:p>bold</text:p></table:table-cell></table:table-row>"#,
    );
    for bytes in styled_inputs(styles, rows) {
        let file = litchi_ops::open_bytes(bytes).must();
        assert!(json(&file, "/S/A1")["format"]["alignment.indent"].is_null());
        let dump = file.dump().must();
        assert_eq!(dump.warnings().len(), 1);
        assert_eq!(dump.warnings()[0].code(), Code::UnsupportedProperty);
        let items = dump.items();
        assert_eq!(items.len(), 3004);
        for item in &items[2..3003] {
            let props = item.props.as_ref().unwrap();
            assert_eq!(props.len(), 1);
            assert!(props.get(Key::wire("value")).is_some());
        }
        let last = items.last().unwrap().props.as_ref().unwrap();
        assert_eq!(last.len(), 4);
        for key in ["font.bold", "fill", "alignment.wrapText"] {
            assert!(last.get(Key::wire(key)).is_some());
        }
        let copy = litchi_ops::create(FileFormat::Ods)
            .must()
            .batch(items, BatchMode::Atomic)
            .must()
            .into_file();
        assert_eq!(text(&copy, "/S/A3001"), "O'Brien");
        assert_eq!(json(&copy, "/S/B3001")["format"]["font.bold"], true);
        assert_eq!(copy.dump().must().items(), items);
    }
}

#[test]
fn calc_lengths_and_partial_border_edits_preserve_other_components() {
    use litchi_ops::Key;
    let style = concat!(
        r#"<style:style style:name="cell" style:family="table-cell">"#,
        r##"<style:table-cell-properties fo:border-top="2.24pt double #fefefe" fo:border-bottom="0.74pt solid" fo:border-left="#ff0000 solid 0.99pt" fo:border-right="solid #aabbcc 1.76pt"/>"##,
        r#"<style:paragraph-properties fo:margin-left="0.278in"/></style:style>"#,
    );
    let row = r#"<table:table-row><table:table-cell table:style-name="cell"/></table:table-row>"#;
    for bytes in styled_inputs(style, row) {
        let file = litchi_ops::open_bytes(bytes.clone()).must();
        let fmt = &json(&file, "/S/A1")["format"];
        assert_eq!(fmt["border.top"], "double");
        assert_eq!(fmt["border.bottom"], "thin");
        assert_eq!(fmt["border.left"], "thin");
        assert_eq!(fmt["border.right"], "medium");
        assert_eq!(fmt["alignment.indent"], 2);
        let same=file.set("/S/A1",props!{Key::wire("border.top")=>"double",Key::wire("border.left")=>"thin",Key::wire("alignment.indent")=>2}).must();
        assert_eq!(same.to_bytes().must(), bytes);
        for (key, value, expected) in [
            ("border.color", "#112233", "0.74pt solid #112233"),
            ("border.color", "#112233", "0.99pt solid #112233"),
            ("border.left", "medium", "1.5pt solid #ff0000"),
        ] {
            let edit = file
                .set("/S/A1", props! {Key::wire(key)=>value})
                .must()
                .to_bytes()
                .must();
            let xml = if edit.starts_with(b"PK") {
                litchi_ods::Package::from_bytes(&edit)
                    .unwrap()
                    .workbook()
                    .unwrap()
                    .content_xml()
                    .to_owned()
            } else {
                String::from_utf8(edit).unwrap()
            };
            assert!(xml.contains(expected), "{expected}");
        }
    }
}

#[test]
fn effective_format_reapplication_preserves_inheritance_patterns_and_script_position() {
    use litchi_ops::Key;
    let styles = concat!(
        r#"<style:style style:name="parent" style:family="table-cell">"#,
        r#"<style:table-cell-properties style:vertical-align="middle" fo:border="0.06pt solid"/>"#,
        r#"<style:paragraph-properties fo:text-align="end"/>"#,
        r#"<style:text-properties style:text-underline-style="solid" style:text-underline-type="double"/></style:style>"#,
        r#"<style:style style:name="cell" style:family="table-cell" style:parent-style-name="parent">"#,
        r##"<style:table-cell-properties style:diagonal-tl-br="0.75pt solid #ff0000" style:diagonal-bl-tr="1.5pt solid #0000ff"/>"##,
        r#"<style:paragraph-properties fo:margin-left="15pt"/>"#,
        r#"<style:text-properties style:text-underline-style="wave" style:text-line-through-style="wave" style:text-position="33.5% 58%"/></style:style>"#,
    );
    let row = r#"<table:table-row><table:table-cell table:style-name="cell"/><table:table-cell/></table:table-row>"#;
    for bytes in styled_inputs(styles, row) {
        let file = litchi_ops::open_bytes(bytes.clone()).must();
        let fmt = &json(&file, "/S/A1")["format"];
        assert_eq!(fmt["superscript"], true);
        assert_eq!(fmt["subscript"], false);
        assert_eq!(fmt["border.left"], "hair");
        assert_eq!(fmt["alignment.indent"], 1);
        assert_eq!(fmt["strike"], true);
        assert_eq!(json(&file, "/S/B1")["format"]["protection.locked"], true);
        for key in ["underline", "border.diagonal", "border.diagonal.color"] {
            assert!(fmt[key].is_null(), "{key}");
        }
        let same=file.set("/S/A1",props!{Key::wire("border.left")=>"hair",Key::wire("alignment.indent")=>1,Key::wire("strike")=>true,Key::wire("subscript")=>false,Key::wire("superscript")=>true,Key::wire("alignment.horizontal")=>"right",Key::wire("alignment.vertical")=>"center",Key::wire("locked")=>true}).must();
        assert_eq!(same.to_bytes().must(), bytes);
    }
}

#[test]
fn replay_keeps_url_text_when_a_later_item_formats_the_same_row() {
    let file = open_bytes("libreoffice-core/sc/qa/unit/data/functions/text/fods/encodeurl.fods");
    let dump = file.dump().must();
    let copy = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(text(&copy, "/sheet[2]/I3"), text(&file, "/sheet[2]/I3"));
}

#[test]
fn enabling_a_diagonal_applies_shared_line_and_color_to_the_new_direction() {
    use litchi_ods::advanced::{CellAttribute, CellFormats};
    use litchi_ops::{Key, props::Props};

    let down = (
        "border.diagonalDown",
        "style:diagonal-tl-br",
        CellAttribute::DiagonalDown,
    );
    let up = (
        "border.diagonalUp",
        "style:diagonal-bl-tr",
        CellAttribute::DiagonalUp,
    );
    let row = r#"<table:table-row><table:table-cell table:style-name="cell"/></table:table-row>"#;
    for ((active, attr, old), (enable, _, new)) in [(down, up), (up, down)] {
        let styles = format!(
            r##"<style:style style:name="cell" style:family="table-cell"><style:table-cell-properties {attr}="1.5pt solid #ff0000"/></style:style>"##
        );
        for bytes in styled_inputs(&styles, row) {
            let file = litchi_ops::open_bytes(bytes).must();
            let line = Key::wire("border.diagonal");
            let color = Key::wire("border.diagonal.color");
            let enable = Key::wire(enable);
            let red = "1.5pt solid #ff0000";
            for (props, expected, retained) in [
                (
                    Props::new()
                        .with(line.clone(), "medium")
                        .with(enable.clone(), true),
                    "1.5pt solid #000000",
                    red,
                ),
                (
                    Props::new()
                        .with(enable.clone(), true)
                        .with(color.clone(), "#FF0000"),
                    "0.75pt solid #ff0000",
                    red,
                ),
                (
                    Props::new()
                        .with(line, "medium")
                        .with(color, "#FF0000")
                        .with(enable, true)
                        .with(Key::wire(active), false),
                    red,
                    "none",
                ),
            ] {
                let output = file.set("/S/A1", &props).must().to_bytes().must();
                let reopened = litchi_ops::open_bytes(output.clone()).must();
                let name = reopened
                    .get("/S/A1")
                    .must()
                    .view()
                    .style()
                    .must()
                    .unwrap()
                    .into_owned();
                let xml = content_xml(&reopened);
                let formats = CellFormats::parse(
                    &xml,
                    litchi_odf_common::XmlStreamLimits::owner_default_value(),
                )
                .unwrap();
                assert_eq!(formats.attribute(&name, new), Some(expected));
                assert_eq!(formats.attribute(&name, old), Some(retained));
                assert_eq!(
                    reopened.set("/S/A1", props).must().to_bytes().must(),
                    output
                );
            }
        }
    }
}

#[test]
fn unchanged_direction_preserves_native_width_and_explicit_edge_overrides() {
    use litchi_ops::Key;
    let styles = concat!(
        r#"<style:style style:name="cell" style:family="table-cell">"#,
        r##"<style:table-cell-properties fo:border-top="1.5pt solid #ff0000" style:diagonal-tl-br="1.49pt solid #ff0000" style:diagonal-bl-tr="none"/></style:style>"##,
    );
    let row = r#"<table:table-row><table:table-cell table:style-name="cell"/><table:table-cell/></table:table-row>"#;
    for bytes in styled_inputs(styles, row) {
        let file = litchi_ops::open_bytes(bytes.clone()).must();
        let same = file
            .set(
                "/S/A1",
                props! {
                    Key::wire("border.diagonalDown")=>true,
                    Key::wire("border.diagonal")=>"medium",
                    Key::wire("border.diagonal.color")=>"#FF0000",
                },
            )
            .must();
        assert_eq!(same.to_bytes().must(), bytes);
        let edited = file
            .set(
                "/S/B1",
                props! {
                    Key::wire("style")=>"cell",
                    Key::wire("border.top")=>"medium",
                    Key::wire("border.all")=>"thin",
                    Key::wire("border.color")=>"#112233",
                    Key::wire("border.diagonal")=>"medium",
                    Key::wire("border.diagonalUp")=>true,
                },
            )
            .must();
        let cell = &json(&edited, "/S/B1")["format"];
        assert_eq!(cell["border.top"], "medium");
        assert_eq!(cell["border.left"], "thin");
        assert_eq!(cell["border.diagonal"], "medium");
        assert_eq!(cell["border.diagonalUp"], true);
    }
}

#[test]
fn explicitly_disabled_diagonal_does_not_take_the_default_direction() {
    use litchi_ops::Key;
    let styles = r#"<style:style style:name="cell" style:family="table-cell"><style:table-cell-properties style:diagonal-tl-br="none"/></style:style>"#;
    let row = r#"<table:table-row><table:table-cell table:style-name="cell"/></table:table-row>"#;
    for bytes in styled_inputs(styles, row) {
        let file = litchi_ops::open_bytes(bytes.clone()).must();
        let same = file
            .set(
                "/S/A1",
                props! {
                    Key::wire("border.diagonalDown")=>false,
                    Key::wire("border.diagonal")=>"medium",
                },
            )
            .must();
        assert_eq!(same.to_bytes().must(), bytes);
        let enabled = file
            .set("/S/A1", props! {Key::wire("border.diagonal")=>"medium"})
            .must();
        assert_eq!(
            json(&enabled, "/S/A1")["format"]["border.diagonalDown"],
            true
        );
    }
}

#[test]
fn cell_hyperlinks_split_repeated_rows_and_columns_and_undo_exactly() {
    use litchi_ops::Key;
    let flat = br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
        <office:body><office:spreadsheet><table:table table:name="S">
        <table:table-column table:number-columns-repeated="3"/>
        <table:table-row table:number-rows-repeated="3">
        <table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>old</text:p></table:table-cell>
        </table:table-row></table:table></office:spreadsheet></office:body></office:document>"#;
    let file = litchi_ops::open_bytes(flat.to_vec()).must();
    let props = || props! {Key::wire("url") => "https://example.org/?a=1&b=2", Key::wire("screentip") => "A & B", Key::wire("display") => "東京"};
    let commit = file.edit(|tx| tx.set("/S/B2", props())).must();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        flat
    );
    let bytes = commit.file().to_bytes().must();
    let file = litchi_ops::open_bytes(bytes.clone()).must();
    assert_eq!(file.set("/S/B2", props()).must().to_bytes().must(), bytes);
    let values = json(&file, "/S/B2");
    assert_eq!(values["format"]["link"], "https://example.org/?a=1&b=2");
    assert_eq!(values["format"]["tooltip"], "A & B");
    assert_eq!(text(&file, "/S/B2"), "東京");
    for other in ["/S/A2", "/S/C2", "/S/B1", "/S/B3"] {
        assert_eq!(text(&file, other), "old");
        assert!(json(&file, other)["format"]["link"].is_null());
    }
    let file = file
        .set(
            "/S/B2",
            props! {Key::wire("tooltip") => litchi_ops::PropValue::Null},
        )
        .must();
    assert!(json(&file, "/S/B2")["format"]["tooltip"].is_null());
    let file = file
        .set("/S/B2", props! {Key::wire("link") => "none"})
        .must();
    assert_eq!(text(&file, "/S/B2"), "東京");
    assert_eq!(file.query("hyperlink").must().count(), 0);
}

#[test]
fn cell_links_and_merges_share_an_edit_and_dump_replays() {
    use litchi_ops::Key;
    let blank = litchi_ops::create(FileFormat::Ods).must();
    let added = blank
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B2")
                .prop(Key::wire("value"), "data")
                .prop(Key::wire("link"), "#Sheet1!A1")
                .prop(Key::wire("merge"), "B2:C3,E2:F3"),
        )
        .must();
    let file = reopen(&added.file);
    assert_eq!(json(&file, "/Sheet1/B2")["format"]["link"], "#Sheet1.A1");
    assert_eq!(json(&file, "/Sheet1/C3")["format"]["merge"], "B2:C3");
    assert_eq!(file.query("mergeCell").must().count(), 2);
    let bytes = file.to_bytes().must();
    assert_eq!(
        file.set("/Sheet1/B2", props! {Key::wire("merge")=>"B2:C3"})
            .must()
            .to_bytes()
            .must(),
        bytes
    );
    for (cell, key, value) in [
        ("C3", "link", "https://example.org"),
        ("B2", "merge", "A1:B2"),
        ("A1", "merge", "A1:A2,A2:A3"),
        ("A1", "merge", "A1:XFD1048576"),
        ("A1", "tooltip", "orphan"),
        ("B2", "link", "javascript:bad"),
    ] {
        assert!(
            file.set(
                format!("/Sheet1/{cell}").as_str(),
                props! {Key::wire(key)=>value}
            )
            .is_err(),
            "{cell} {key}"
        );
    }
    assert_eq!(file.to_bytes().must(), bytes);
    let dump = file.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    let replay = blank.batch(dump.items(), BatchMode::Atomic).must();
    assert_eq!(text(replay.file(), "/Sheet1/B2"), "data");
    let file = reopen(
        &file
            .set("/Sheet1/B2", props! {Key::wire("merge")=>false})
            .must(),
    );
    assert_eq!(file.query("mergeCell").must().count(), 1);
    assert_eq!(text(&file, "/Sheet1/B2"), "data");
    assert!(
        file.set("/Sheet1/A1", props! {Key::wire("merge")=>"A1:B2"})
            .is_err()
    );
}

#[test]
fn extended_cell_style_does_not_drop_link_or_merge_changes() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Ods)
        .must()
        .set(
            "/Sheet1/A1",
            props! {
                Key::wire("alignment.horizontal") => "center",
                Key::wire("link") => "https://example.org/",
                Key::wire("merge") => "A1:B1"
            },
        )
        .must();
    let reopened = reopen(&file);
    let props = &json(&reopened, "/Sheet1/A1")["format"];
    assert_eq!(props["alignment.horizontal"], "center");
    assert_eq!(props["link"], "https://example.org/");
    assert_eq!(props["merge"], "A1:B1");
}
