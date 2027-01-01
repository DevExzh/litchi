//! Cut and insert and swap semantics through all three command paths.

use super::*;

fn reorder(
    file: &File,
    path: &'static str,
    other: Option<&'static str>,
    index: Option<i32>,
) -> File {
    let mut item = BatchItem::new(if other.is_some() { "swap" } else { "move" });
    item.path = Some(path.into());
    item.path2 = other.map(Into::into);
    item.index = index;
    let opts = Options::new().unsupported(Unsupported::Warn);
    let bytes = file.to_bytes().unwrap();
    let after = file
        .apply_with(&item, &opts)
        .unwrap_or_else(|e| panic!("{path}: {}", e.message()));
    assert!(after.value().changed && after.value().warnings.is_empty());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([&item], &opts.mode(mode)).unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            after.file().to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    after.into_file()
}

#[test]
fn sparse_rows_and_columns_move_with_their_dependants() {
    let book = new()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .set(
            "/Sheet1/B2",
            props! {Key::wire("value")=>12,Key::wire("link")=>"https://example.org/"},
        )
        .unwrap()
        .set("/Sheet1/D5", props! {Key::wire("value")=>45})
        .unwrap()
        .set("/Sheet1/C3", props! {Key::wire("formula")=>"$B$2+D5"})
        .unwrap()
        .set(
            "/Other/A1",
            props! {Key::wire("formula")=>"SUM(Sheet1!B1:B2)"},
        )
        .unwrap()
        .set("/Sheet1/row[2]", props! {Key::wire("height")=>25})
        .unwrap()
        .set("/Sheet1/col[B]", props! {Key::wire("width")=>20})
        .unwrap();
    let rows = reorder(&book, "/Sheet1/row[2]", None, Some(4));
    assert_eq!(text(&rows, "/Sheet1/B5").as_deref(), Some("12"));
    assert_eq!(
        read(&rows, "/Sheet1/row[5]", "height").as_deref(),
        Some("25pt")
    );
    assert_eq!(
        read(&rows, "/Sheet1/C2", "formula").as_deref(),
        Some("$B$5+D4")
    );
    assert_eq!(
        read(&rows, "/Other/A1", "formula").as_deref(),
        Some("SUM(Sheet1!B1:B5)")
    );
    let cols = reorder(&rows, "/Sheet1/col[B]", Some("/Sheet1/col[D]"), None);
    assert_eq!(text(&cols, "/Sheet1/D5").as_deref(), Some("12"));
    assert_eq!(text(&cols, "/Sheet1/B4").as_deref(), Some("45"));
    assert_eq!(
        read(&cols, "/Sheet1/col[D]", "width").as_deref(),
        Some("20")
    );
    assert_eq!(
        read(&cols, "/Sheet1/C2", "formula").as_deref(),
        Some("$D$5+B4")
    );
    assert_eq!(
        read(&cols, "/Sheet1/hyperlink[1]", "ref").as_deref(),
        Some("D5")
    );
    let cols = reorder(&cols, "/Sheet1/col[D]", None, Some(0));
    let rows = reorder(&cols, "/Sheet1/row[4]", Some("/Sheet1/row[5]"), None);
    assert_eq!(text(&rows, "/Sheet1/A4").as_deref(), Some("12"));
    assert_eq!(text(&rows, "/Sheet1/C5").as_deref(), Some("45"));
    assert_eq!(
        read(&rows, "/Sheet1/D2", "formula").as_deref(),
        Some("$A$4+C5")
    );
}

fn part(file: &File, path: &str) -> String {
    use litchi_opc::{OpcPackage, PackURI};
    let pkg = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let data = pkg.get_part(&PackURI::new(path).unwrap()).unwrap();
    std::str::from_utf8(data.blob()).unwrap().to_owned()
}

#[test]
fn merges_notes_and_their_boxes_move_as_a_unit() {
    let book = new()
        .set("/Sheet1/A1", props! {Key::wire("value")=>1})
        .unwrap()
        .set("/Sheet1/E2:F3", props! {Key::wire("merge")=>true})
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("comment")
                .prop(Key::wire("ref"), "H3")
                .prop(Key::wire("text"), "note"),
        )
        .unwrap()
        .file;
    let original = book.to_bytes().unwrap();
    let after = reorder(&book, "/Sheet1/row[1]", None, Some(4));
    assert!(part(&after, "/xl/worksheets/sheet1.xml").contains(r#"mergeCell ref="E1:F2""#));
    assert!(part(&after, "/xl/comments1.xml").contains(r#"ref="H2""#));
    assert!(part(&after, "/xl/drawings/vmlDrawing1.vml").contains("<x:Row>1</x:Row>"));
    let error = book.move_to("/Sheet1/row[2]", 4usize).unwrap_err();
    assert!(error.message().contains("merged range"), "{error}");
    assert_eq!(book.to_bytes().unwrap(), original.as_slice());
}

#[test]
fn a_cut_through_a_chart_adjusts_each_marker_and_each_source() {
    let bytes = include_bytes!("../../../../test-data/ooxml/defined-names/chart-usershape.xlsx");
    let book = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let after = reorder(&book, "/Data/row[2]", None, Some(8));
    let chart = part(&after, "/xl/charts/chart1.xml");
    assert!(chart.contains("Data!$B$1:$B$4") && chart.contains("Data!$A$1:$A$4"));
    let drawing = part(&after, "/xl/drawings/drawing1.xml");
    assert!(drawing.contains("<xdr:row>5</xdr:row>") && drawing.contains("<xdr:row>20</xdr:row>"));
    assert_eq!(
        part(&book, "/xl/drawings/drawing2.xml"),
        part(&after, "/xl/drawings/drawing2.xml")
    );
}

#[test]
fn pictures_rules_and_formula_caches_follow_the_edited_range() {
    let bytes = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx"
    );
    let book = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let after = reorder(&book, "/Sheet1/col[A]", None, Some(2));
    let sheet = part(&after, "/xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"conditionalFormatting sqref="A3:A8""#));
    assert!(part(&after, "/xl/drawings/drawing1.xml").contains("<xdr:col>2</xdr:col>"));
    let after = reorder(&book, "/Sheet1/row[4]", None, Some(10));
    let sheet = part(&after, "/xl/worksheets/sheet1.xml");
    assert!(sheet.contains("<f>SUM(B3:B7)</f></c>"), "{sheet}");
}

#[test]
fn tracked_grid_edits_explain_how_to_preserve_or_end_tracking() {
    let source =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let book = litchi_ops::open_bytes(source.to_vec()).unwrap();
    for error in [
        book.move_to("/Sheet1/row[2]", 3usize).unwrap_err(),
        book.remove("/Sheet1/col[B]").unwrap_err(),
    ] {
        assert!(
            error.message().contains("revision history")
                && error.message().contains("Share Workbook (Legacy)"),
            "{error}"
        );
    }
    assert_eq!(book.to_bytes().unwrap(), source.as_slice());
}

#[test]
fn threaded_comments_follow_their_notes_and_keep_their_ids() {
    let source =
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/right-to-left.xlsx");
    let book = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let moved = reorder(&book, "/English/row[3]", None, Some(0));
    for path in [
        "/xl/threadedComments/threadedComment1.xml",
        "/xl/comments1.xml",
    ] {
        let before = part(&book, path);
        assert!(before.contains(r#"ref="A3""#));
        assert_eq!(
            part(&moved, path),
            before.replace(r#"ref="A3""#, r#"ref="A1""#)
        );
    }
}

#[test]
fn whole_line_names_breaks_and_frozen_headings_follow_a_cut_like_excel() {
    let source =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx");
    let book = litchi_ops::open_bytes(source.to_vec()).unwrap();
    // The break above row 20 and the names of whole lines move along.
    let after = reorder(&book, "/Sheet1/row[20]", None, Some(2));
    assert!(part(&after, "/xl/worksheets/sheet1.xml").contains(r#"<brk id="2""#));
    assert!(part(&after, "/xl/workbook.xml").contains("Sheet1!$15:$16"));
    let after = reorder(&after, "/Sheet1/col[J]", None, Some(1));
    let names = part(&after, "/xl/workbook.xml");
    assert!(names.contains("Sheet1!$B:$B") && !names.contains("Sheet1!$J:$J"));
    // Exchanging the two rows above a break leaves it in place.
    let after = reorder(&book, "/Sheet1/row[18]", Some("/Sheet1/row[7]"), None);
    assert!(part(&after, "/xl/worksheets/sheet1.xml").contains(r#"<brk id="19""#));

    // So does a row inserted directly at the break.
    let after = book
        .add(
            "/Sheet1",
            NewNode::wire("row").at(litchi_ops::Placement::Position(litchi_core::Position::new(
                19,
            ))),
        )
        .unwrap()
        .file;
    assert!(part(&after, "/xl/worksheets/sheet1.xml").contains(r#"<brk id="20""#));

    let book = new()
        .set("/Sheet1/A1:A5", props! {Key::wire("value")=>1})
        .unwrap()
        .set("/Sheet1", props! {Key::wire("freeze")=>"A2"})
        .unwrap();
    let after = reorder(&book, "/Sheet1/row[1]", None, Some(3));
    let sheet = part(&after, "/xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains(r#"ySplit="1""#) && sheet.contains(r#"topLeftCell="A2""#),
        "{sheet}"
    );
}
