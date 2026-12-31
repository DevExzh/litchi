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

#[test]
fn positioned_notes_use_the_physical_size_of_changed_lines() {
    use super::part;
    use super::structure::{input, packed};
    let styles = r#"<style:style style:family="table-row" style:name="tall"><style:table-row-properties style:row-height="36pt"/></style:style><style:style style:family="table-column" style:name="wide"><style:table-column-properties style:column-width="20mm"/></style:style>"#;
    let rows = r#"<table:table-row table:style-name="tall" table:number-rows-repeated="2"><table:table-cell/></table:table-row><table:table-row><table:table-cell/><table:table-cell><office:annotation xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:display="true" svg:x="1in" svg:y="3cm" svg:width="2cm"/></table:table-cell></table:table-row>"#;
    let xml = part(&input(styles, "", rows, "", ""), "content.xml").replace(
        "<table:table-column ",
        r#"<table:table-column table:style-name="wide" "#,
    );
    let file = packed(&xml).must();
    let add = |kind: &'static str, at| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/S".into());
        item.kind = Some(kind.into());
        item.index = Some(at);
        item
    };
    let items = [add("row", 1), add("row", 2), add("col", 0)];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch(&items, mode).must();
        let out = part(edit.file(), "content.xml");
        assert!(
            out.contains(r#"svg:x="4.54cm" svg:y="5.54cm" svg:width="2cm""#),
            "{out}"
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
    let cut = file.remove("/S/row[1]").must().remove("/S/col[A]").must();
    assert!(part(&cut, "content.xml").contains(r#"svg:x="0.54cm" svg:y="1.73cm" svg:width="2cm""#));
}

#[test]
fn a_shifted_caption_stops_at_the_sheet_edge() {
    use super::structure::{input, packed};
    let styles = r#"<style:style style:family="table-row" style:name="tall"><style:table-row-properties style:row-height="9mm"/></style:style><style:style style:family="table-column" style:name="wide"><style:table-column-properties style:column-width="20mm"/></style:style>"#;
    let rows = r#"<table:table-row table:style-name="tall"><table:table-cell/></table:table-row><table:table-row><table:table-cell/><table:table-cell><office:annotation xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:x="0.2in" svg:y="2mm"/></table:table-cell></table:table-row>"#;
    let xml = super::part(&input(styles, "", rows, "", ""), "content.xml").replace(
        "<table:table-column ",
        r#"<table:table-column table:style-name="wide" "#,
    );
    let cut = packed(&xml)
        .must()
        .remove("/S/row[1]")
        .must()
        .remove("/S/col[A]")
        .must();
    assert!(super::part(&cut, "content.xml").contains(r#"svg:x="0cm" svg:y="0cm""#));
}

#[test]
fn printer_only_notes_in_hidden_rows_keep_their_display_flag() {
    let note = r#"<office:annotation xmlns:drawooo="http://openoffice.org/2010/draw" drawooo:display="printer" office:display="true"/>"#;
    let rows = format!(
        r#"<table:table-row table:visibility="collapse"><table:table-cell>{note}</table:table-cell></table:table-row>"#
    );
    let file = super::structure::input("", "", &rows, "", "");
    let after = file
        .add(
            "/S",
            NewNode::wire("row").at(litchi_ops::Placement::Position(litchi_core::Position::new(
                0,
            ))),
        )
        .must()
        .file;
    assert!(super::part(&after, "content.xml").contains(note));
}

#[test]
fn moving_a_line_repositions_both_its_note_and_the_displaced_note() {
    let styles = r#"<style:style style:family="table-row" style:name="a"><style:table-row-properties style:row-height="1cm"/></style:style><style:style style:family="table-row" style:name="b"><style:table-row-properties style:row-height="2cm"/></style:style>"#;
    let row = |style, y| {
        format!(
            r#"<table:table-row table:style-name="{style}"><table:table-cell><office:annotation xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:y="{y}cm"/></table:table-cell></table:table-row>"#
        )
    };
    let file = super::structure::input(styles, "", &(row("a", 1) + &row("b", 4)), "", "");
    let moved = file
        .move_to(
            "/S/row[1]",
            litchi_ops::Placement::Position(litchi_core::Position::new(1)),
        )
        .must();
    assert_eq!(
        super::part(&moved, "content.xml")
            .matches(r#"svg:y="3cm""#)
            .count(),
        2
    );
}

#[test]
fn hidden_lines_have_zero_extent_for_note_removals_and_moves() {
    use super::{
        part,
        structure::{input, packed},
    };
    use litchi_ops::Placement;
    let pos = |n| Placement::Position(litchi_core::Position::new(n));
    let styles = r#"<style:style style:family="table-row" style:name="r"><style:table-row-properties style:row-height="1cm"/></style:style><style:style style:family="table-column" style:name="c"><style:table-column-properties style:column-width="2cm"/></style:style>"#;
    let note = r#"<table:table-cell><office:annotation xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:x="3cm" svg:y="2cm"/></table:table-cell>"#;
    let original = |visibility: &str| {
        let rows = format!(
            r#"<table:table-row table:style-name="r">{note}</table:table-row><table:table-row table:style-name="r" table:visibility="{visibility}" table:number-rows-repeated="2"><table:table-cell/></table:table-row><table:table-row table:style-name="r"><table:table-cell table:number-columns-repeated="3"/>{note}</table:table-row>"#
        );
        let xml = part(&input(styles, "", &rows,"",""), "content.xml").replace(
            r#"<table:table-column table:number-columns-repeated="4"/>"#,
            r#"<table:table-column table:style-name="c"/><table:table-column table:style-name="c" table:visibility="collapse" table:number-columns-repeated="2"/><table:table-column table:style-name="c"/>"#);
        packed(&xml).must()
    };
    let count = |f: &File, xy: &str| part(f, "content.xml").matches(xy).count();
    for visibility in ["collapse", "filter"] {
        let file = original(visibility);
        let unchanged = r#"svg:x="3cm" svg:y="2cm""#;
        for path in ["/S/row[2]", "/S/col[B]"] {
            assert_eq!(count(&file.remove(path).must(), unchanged), 2, "{path}");
            assert_eq!(
                count(&file.move_to(path, pos(3)).must(), unchanged),
                2,
                "{path}"
            );
        }
        // Only one visible line is crossed in either direction.
        for (path, to, expected) in [
            ("/S/row[1]", 3, r#"svg:y="3cm""#),
            ("/S/row[4]", 0, r#"svg:y="1cm""#),
            ("/S/col[A]", 3, r#"svg:x="5cm""#),
            ("/S/col[D]", 0, r#"svg:x="1cm""#),
        ] {
            assert_eq!(
                count(&file.move_to(path, pos(to)).must(), expected),
                1,
                "{path}"
            );
        }
        let added = file.add("/S", NewNode::wire("row").at(pos(3))).must().file;
        assert_eq!(count(&added, r#"svg:y="3cm""#), 1);
        if visibility == "filter" {
            let added = file.add("/S", NewNode::wire("row").at(pos(2))).must().file;
            assert_eq!(count(&added, unchanged), 2);
        }
    }
}

#[test]
fn captions_keep_their_offset_when_rows_become_visible() {
    use super::{part, structure::input};
    let styles = r#"<style:style style:family="table-row" style:name="r"><style:table-row-properties style:row-height="1cm"/></style:style>"#;
    let rows = r#"<table:table-row table:style-name="r"><table:table-cell/></table:table-row><table:table-row table:style-name="r" table:visibility="filter" table:number-rows-repeated="2"><table:table-cell/></table:table-row><table:table-row table:style-name="r"><table:table-cell/><table:table-cell><office:annotation xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:y="1cm"/></table:table-cell></table:table-row>"#;
    let filter = r#"<table:database-ranges><table:database-range table:name="Sales" table:target-range-address="S.A1:S.D3"><table:filter><table:filter-condition table:field-number="0" table:operator="=" table:value="a"/></table:filter></table:database-range></table:database-ranges>"#;
    let file = input(styles, "", rows, "", filter);
    let y = |file: &File, expected: &str| {
        assert!(part(file, "content.xml").contains(&format!(r#"svg:y="{expected}cm""#)))
    };
    y(
        &file
            .set("/S/row[1]", props! {Key::wire("height")=>"2cm"})
            .must(),
        "2",
    );
    y(
        &file
            .set("/S/row[2]", props! {Key::wire("hidden")=>false})
            .must(),
        "2",
    );
    for props in [
        props! {Key::wire("hidden")=>false,Key::wire("height")=>"2cm"},
        props! {Key::wire("height")=>"2cm",Key::wire("hidden")=>false},
    ] {
        y(&file.set("/S/row[3]", props).must(), "3");
    }
    let out = file.remove("/S/col[A]").must();
    y(&out, "3");
}
