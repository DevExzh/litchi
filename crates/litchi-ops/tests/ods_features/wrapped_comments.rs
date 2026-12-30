//! An annotation belongs to a logical cell, regardless of worksheet wrappers.

use super::{File, Must, prop, reopen, workbook};
use litchi_ops::{BatchItem, BatchMode, Key, NewNode, Props, props};

fn sample(flat: bool) -> File {
    let row = "<table:table-row>\n     <table:table-cell/>\n    </table:table-row>";
    let body = format!(
        r#"<office:body><office:spreadsheet>
 <table:table table:name="Data">
  <table:table-header-columns><table:table-column/></table:table-header-columns>
  <table:table-header-rows>
   {row}
  </table:table-header-rows>
  <table:table-row-group>
   {row}
   <table:table-row-group table:display="false">
    <table:table-rows>{row}</table:table-rows>
   </table:table-row-group>
  </table:table-row-group>
  {row}
 </table:table>
 <table:table table:name="Other"><table:table-column/>{row}</table:table>
</office:spreadsheet></office:body>"#
    );
    let ns = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3""#;
    let bytes = if flat {
        format!(r#"<office:document {ns} office:mimetype="application/vnd.oasis.opendocument.spreadsheet">{body}</office:document>"#).into_bytes()
    } else {
        let ns = ns.replace('\n', "");
        let body = body.lines().map(str::trim).collect::<String>();
        let xml = format!("<office:document-content {ns}>{body}</office:document-content>");
        litchi_ods::Builder::new()
            .content_xml(xml)
            .build()
            .unwrap()
            .as_bytes()
            .to_vec()
    };
    litchi_ops::open_bytes(bytes).must()
}

fn note(cell: &'static str) -> NewNode<'static> {
    NewNode::wire("comment")
        .prop(Key::wire("ref"), cell)
        .prop(Key::wire("text"), "one")
}

#[test]
fn annotations_follow_wrapped_rows_across_sheets() {
    for flat in [false, true] {
        let mut file = sample(flat);
        let sites = [
            ("/Data", "A1"),
            ("/Data", "A2"),
            ("/Data", "A3"),
            ("/Data", "A4"),
            ("/Other", "A1"),
        ];
        for (sheet, cell) in sites {
            file = file.add(sheet, note(cell)).must().file;
        }
        for (i, (sheet, cell)) in sites.into_iter().rev().enumerate() {
            let path = format!("{sheet}/comment[{}]", if i == 0 { 1 } else { 5 - i });
            file = reopen(&file, i % 2 == 0);
            assert_eq!(file.query("comment").must().count(), 5 - i);
            assert_eq!(
                prop(&file, &path, "anchoredTo"),
                Some(format!("{sheet}/{cell}"))
            );
            let before = file.to_bytes().must();
            file = file
                .set(path.as_str(), props! {Key::wire("text")=>"one"})
                .must();
            assert_eq!(file.to_bytes().must(), before);
            file = file
                .set(path.as_str(), props! {Key::wire("text")=>"two"})
                .must();
            assert_eq!(prop(&file, &path, "text").as_deref(), Some("two"));
            file = file.remove(path.as_str()).must();
        }
        assert_eq!(file.query("comment").must().count(), 0);
    }
}

#[test]
fn add_and_edit_after_wrapping_an_existing_annotation() {
    let file = workbook().add("/Sheet1", note("A1")).must().file;
    let mut title = BatchItem::new("set");
    title.path = Some("/Sheet1".into());
    title.props = Some(
        Props::new()
            .with(Key::wire("printTitleRows"), "1:1")
            .with(Key::wire("rowGroups"), "2:3,3:3"),
    );
    let mut add = BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("comment".into());
    add.props = Some(
        Props::new()
            .with(Key::wire("ref"), "A3")
            .with(Key::wire("text"), "new"),
    );
    let edit = |text: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/comment[1]".into());
        item.props = Some(Props::new().with(Key::wire("text"), text));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file
            .batch([title.clone(), add.clone(), edit("two"), edit("one")], mode)
            .must();
        let after = commit.file();
        assert_eq!(
            prop(after, "/Sheet1/comment[1]", "text").as_deref(),
            Some("one")
        );
        assert_eq!(
            prop(after, "/Sheet1/comment[2]", "anchoredTo").as_deref(),
            Some("/Sheet1/A3")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn added_annotation_precedes_paragraphs_in_the_cell() {
    let book = workbook()
        .set("/Sheet1", props! {Key::wire("printTitleRows")=>"1:1"})
        .must();
    let after = book.add("/Sheet1", note("A1")).must().file;
    let xml = super::part(&after, "content.xml");
    let row = xml.split_once("<table:table-header-rows>").unwrap().1;
    assert!(row.find("<office:annotation").unwrap() < row.find("<text:p").unwrap());
    assert_eq!(prop(&after, "/Sheet1/A1", "value").as_deref(), Some("1"));
}

#[test]
fn a_cell_note_moves_with_its_owner_and_only_once() {
    let pos = |i| litchi_ops::Placement::Position(litchi_core::Position::new(i));
    for file in [workbook(), super::calc()] {
        let file = file
            .add("/sheet[1]", note("A2").prop(Key::wire("author"), "Lee"))
            .must()
            .file;
        let check = |file: &File, cell: &str| {
            assert_eq!(file.query("comment").must().count(), 1);
            assert_eq!(
                prop(file, "/sheet[1]/comment[1]", "author").as_deref(),
                Some("Lee")
            );
            assert!(
                prop(file, "/sheet[1]/comment[1]", "anchoredTo")
                    .unwrap()
                    .ends_with(cell)
            );
        };
        check(&file.move_to("/sheet[1]/row[2]", pos(0)).must(), "/A1");
        let changed = file
            .add("/sheet[1]", NewNode::wire("col").at(pos(0)))
            .must()
            .file;
        check(&changed, "/B2");
        check(
            &changed
                .add("/sheet[1]", NewNode::wire("row").at(pos(1)))
                .must()
                .file,
            "/B3",
        );
        assert_eq!(
            changed
                .remove("/sheet[1]/col[B]")
                .must()
                .query("comment")
                .must()
                .count(),
            0
        );
    }
}
