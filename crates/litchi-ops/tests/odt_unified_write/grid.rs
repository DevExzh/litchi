//! Grid edits keep the content of each surviving cell and its addressable position.
use super::{CELL, ROW, TABLE, flat_table, flat_xml, open, prop, reopen, text};
use litchi_ops::{BatchItem, BatchMode, File, Key, NewNode, Placement, props};

const SECOND: &str = "/body/tbl[1]/tr[2]";
const COL: &str = "/body/tbl[1]/col[1]";
const COLUMNS: &str = r#"<table:table-column table:number-columns-repeated="3"/>"#;
const MERGED: &str = r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2"><text:p><text:span>A</text:span> <text:span>B</text:span></text:p></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>C</text:p></table:table-cell></table:table-row>
<table:table-row><table:covered-table-cell><text:p text:style-name="Default"/></table:covered-table-cell><table:covered-table-cell/><table:table-cell><text:p>D</text:p></table:table-cell></table:table-row>
<table:table-row><table:table-cell><text:p>E</text:p></table:table-cell><table:table-cell><text:p>F</text:p></table:table-cell><table:table-cell><text:p>G</text:p></table:table-cell></table:table-row>"#;

fn merged() -> File {
    flat_table(
        r#"<style:style style:name="Default" style:family="paragraph"/>"#,
        COLUMNS,
        MERGED,
    )
}

#[test]
fn editing_a_column_changes_every_row_and_repairs_merges() {
    let add = NewNode::wire("column").at(Placement::before("/body/tbl[1]/col[2]").unwrap());
    let file = reopen(&merged().add(TABLE, add).unwrap().file);
    assert_eq!(prop(&file, CELL, "colspan").as_deref(), Some("3"));
    assert_eq!(text(&file, &format!("{SECOND}/tc[4]")), "D");
    let file = reopen(&file.remove(COL).unwrap());
    assert_eq!(text(&file, CELL), "A B");
    assert_eq!(prop(&file, CELL, "colspan").as_deref(), Some("2"));
    let file = reopen(
        &file
            .move_to(
                "/body/tbl[1]/col[3]",
                Placement::before("/body/tbl[1]/col[2]").unwrap(),
            )
            .unwrap(),
    );
    assert_eq!(text(&file, &format!("{ROW}/tc[2]")), "C");
    assert_eq!(text(&file, &format!("{SECOND}/tc[2]")), "D");
    assert_eq!(prop(&file, CELL, "rowspan").as_deref(), Some("2"));
    assert_eq!(text(&file, "/body/tbl[1]/tr[3]/tc[2]"), "G");
}

#[test]
fn cell_shifts_update_references_from_other_rows() {
    let file = open("corpus/writer-table.odt");
    let total = format!("{SECOND}/tc[2]");
    let file = file
        .set(
            &total,
            props! {Key::wire("value")=>3,Key::wire("formula")=>"<A1>+1"},
        )
        .unwrap();
    let first = text(&file, CELL);
    let file = reopen(
        &file
            .add(
                ROW,
                NewNode::wire("cell")
                    .prop(Key::wire("text"), "Label")
                    .at(Placement::Start),
            )
            .unwrap()
            .file,
    );
    assert_eq!(text(&file, CELL), "Label");
    assert_eq!(text(&file, &format!("{ROW}/tc[2]")), first);
    assert_eq!(prop(&file, &total, "formula").as_deref(), Some("<B1>+1"));
    assert_eq!(prop(&file, &total, "value").as_deref(), Some("3"));
    let file = reopen(&file.move_to(CELL, Placement::End).unwrap());
    assert_eq!(text(&file, CELL), first);
    assert_eq!(prop(&file, &total, "formula").as_deref(), Some("<A1>+1"));
    let file = reopen(&file.remove(CELL).unwrap());
    assert_eq!(text(&file, &format!("{ROW}/tc[2]")), "Label");
    assert_eq!(text(&file, &format!("{SECOND}/tc[1]")), "Cell 3 (bold)");
    assert_eq!(prop(&file, &total, "value"), None);
    assert_eq!(prop(&file, &total, "formula").as_deref(), Some("<?>+1"));
    let same = file
        .set(&total, props! {Key::wire("formula")=>"<?>+1"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let file = reopen(&merged().remove(CELL).unwrap());
    assert_eq!(text(&file, CELL), "A B");
}

#[test]
fn row_copy_and_move_keep_content_once_per_copy() {
    let last = "/body/tbl[1]/tr[3]";
    let moved = reopen(
        &merged()
            .move_to(last, Placement::before(SECOND).unwrap())
            .unwrap(),
    );
    assert_eq!(text(&moved, CELL), "A B");
    assert_eq!(
        flat_xml(&moved).matches("<text:span>A</text:span>").count(),
        1
    );
    assert_eq!(text(&moved, &format!("{SECOND}/tc[1]")), "E");
    assert_eq!(text(&moved, &format!("{last}/tc[3]")), "D");
    assert!(flat_xml(&moved).contains(r#"<text:p text:style-name="Default"/></table:table-cell>"#));
    let dup = reopen(&moved.add(TABLE, NewNode::copy_from(ROW)).unwrap().file);
    assert_eq!(text(&dup, "/body/tbl[1]/tr[4]/tc[1]"), "A B");
    assert_eq!(dup.query("/body/tbl[1]/tr").unwrap().count(), 4);
}

#[test]
fn batches_restore_the_package_and_replay_the_edited_grid() {
    let file = open("corpus/writer-table.odt");
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let mut col = BatchItem::new("add");
        col.parent = Some(TABLE.into());
        col.kind = Some("column".into());
        let mut duplicate = BatchItem::new("add");
        duplicate.parent = Some(TABLE.into());
        duplicate.from = Some(ROW.into());
        let mut mv = BatchItem::new("move");
        mv.path = Some(COL.into());
        mv.index = Some(1);
        let mut delete = BatchItem::new("remove");
        delete.path = Some(CELL.into());
        let result = file.batch([col, duplicate, mv, delete], mode).unwrap();
        let saved = reopen(result.file());
        assert_eq!(text(&saved, CELL), "Cell 1");
        assert_eq!(text(&saved, "/body/tbl[1]/tr[3]/tc[1]"), "Cell 2");
        let restored = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
        let replay = litchi_ops::create(super::FileFormat::Odt)
            .unwrap()
            .batch(saved.dump().unwrap().items(), mode)
            .unwrap();
        assert_eq!(replay.file().text().unwrap(), saved.text().unwrap());
    }
}

#[test]
fn moving_one_repeated_column_keeps_the_split_declaration_and_defaults() {
    let src = flat_table(
        "",
        r#"<table:table-column table:default-cell-style-name="A" table:number-columns-repeated="2"/><table:table-column table:default-cell-style-name="B"/>"#,
        r#"<table:table-row><table:table-cell table:number-columns-repeated="2"/><table:table-cell><text:p>last</text:p></table:table-cell></table:table-row>"#,
    );
    let moved = reopen(&src.move_to(COL, Placement::End).unwrap());
    let xml = flat_xml(&moved);
    let defaults: Vec<_> = xml
        .split("default-cell-style-name=\"")
        .skip(1)
        .map(|s| s.split('"').next().unwrap())
        .collect();
    assert_eq!(defaults, ["A", "B", "A"]);
    assert_eq!(text(&moved, &format!("{ROW}/tc[2]")), "last");
}

#[test]
fn nested_formula_tracks_the_outer_cell_and_an_unrelated_result_stays() {
    let source = flat_table(
        "",
        COLUMNS,
        r#"<table:table-row>
<table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>
<table:table-cell office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell>
<table:table-cell><table:table table:name="Nested"><table:table-column table:number-columns-repeated="2"/><table:table-row>
<table:table-cell table:formula="ooow:&lt;T.B1&gt;" office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell>
<table:table-cell table:formula="ooow:&lt;T.A1&gt;" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>
</table:table-row></table:table></table:table-cell></table:table-row>"#,
    );
    let moved = reopen(
        &source
            .move_to("/body/tbl[1]/col[2]", Placement::End)
            .unwrap(),
    );
    let inner = format!("{ROW}/tc[2]/tbl[1]/tr[1]");
    let first = format!("{inner}/tc[1]");
    assert_eq!(prop(&moved, &first, "value").as_deref(), Some("4"));
    assert_eq!(prop(&moved, &first, "formula").as_deref(), Some("<T.C1>"));
    assert_eq!(
        prop(&moved, &format!("{inner}/tc[2]"), "value").as_deref(),
        Some("2")
    );
}

#[test]
fn cell_add_applies_all_properties_or_reports_the_requested_key() {
    use litchi_ops::{
        ItemResult, Props,
        batch::{Options, Unsupported},
    };
    let src = open("corpus/writer-table.odt");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for reverse in [false, true] {
            let mut item = BatchItem::new("add");
            item.parent = Some(ROW.into());
            item.kind = Some("cell".into());
            item.index = Some(0);
            let props = if reverse {
                props! {Key::wire("fill")=>"#123456",Key::wire("value")=>25}
            } else {
                props! {Key::wire("value")=>25,Key::wire("fill")=>"#123456"}
            };
            let mut assignments = Props::new();
            assignments.extend(props);
            assignments.push(Key::wire("CoLsPaN"), 2);
            item.props = Some(assignments);
            let result = src
                .batch_with(
                    [item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!()
            };
            assert_eq!(applied.warnings[0].property_wire(), Some("CoLsPaN"));
            assert_eq!(prop(result.file(), CELL, "value").as_deref(), Some("25"));
            assert_eq!(
                prop(result.file(), CELL, "fill").as_deref(),
                Some("#123456")
            );
            let back = result.patch().inverse().apply(result.file()).unwrap();
            assert_eq!(back.to_bytes().unwrap(), src.to_bytes().unwrap());
        }
    }
    for props in [
        props! {Key::wire("value")=>2,Key::wire("text")=>"A"},
        props! {Key::wire("text")=>"A",Key::wire("value")=>2},
    ] {
        assert!(
            src.add(ROW, NewNode::wire("cell").with_props(props).unwrap())
                .is_err()
        );
    }
}

#[test]
fn a_copy_can_start_at_the_same_offset_as_an_indented_row_that_loses_a_merge() {
    let rows = MERGED.replace("<table:table-row>", "<table:table-row>\n  ");
    let src = flat_table(
        r#"<style:style style:name="Default" style:family="paragraph"/>"#,
        COLUMNS,
        &rows,
    );
    let saved = reopen(
        &src.add(
            TABLE,
            NewNode::copy_from("/body/tbl[1]/tr[3]").at(Placement::before(SECOND).unwrap()),
        )
        .unwrap()
        .file,
    );
    assert_eq!(text(&saved, &format!("{SECOND}/tc[1]")), "E");
    assert_eq!(text(&saved, "/body/tbl[1]/tr[3]/tc[3]"), "D");
}

#[test]
fn a_promoted_formula_does_not_show_the_removed_rows_result() {
    let src = flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell table:number-rows-spanned="2" table:formula="ooow:&lt;B1&gt;*2" office:value-type="float" office:value="20"><text:p>20</text:p></table:table-cell><table:table-cell><text:p>10</text:p></table:table-cell></table:table-row><table:table-row><table:covered-table-cell/><table:table-cell><text:p>30</text:p></table:table-cell></table:table-row>"#,
    );
    let edited = reopen(&src.remove(ROW).unwrap());
    assert_eq!(text(&edited, CELL), "");
    assert_eq!(prop(&edited, CELL, "value"), None);
    assert_eq!(prop(&edited, CELL, "formula").as_deref(), Some("<?>*2"));
    assert_eq!(text(&edited, &format!("{ROW}/tc[2]")), "30");
}

#[test]
fn changing_a_vertical_span_and_its_formula_uses_one_cell_tag() {
    let src = flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell table:number-rows-spanned="2" table:formula="ooow:&lt;B2&gt;*2" office:value-type="float" office:value="60"><text:p>60</text:p></table:table-cell><table:table-cell><text:p>10</text:p></table:table-cell></table:table-row><table:table-row><table:covered-table-cell/><table:table-cell><text:p>30</text:p></table:table-cell></table:table-row>"#,
    );
    let insert = NewNode::wire("row").at(Placement::before(SECOND).unwrap());
    let edited = reopen(&src.add(TABLE, insert).unwrap().file);
    assert_eq!(prop(&edited, CELL, "rowspan").as_deref(), Some("3"));
    assert_eq!(prop(&edited, CELL, "formula").as_deref(), Some("<B3>*2"));
    assert_eq!(text(&edited, CELL), "60");
    let promoted = reopen(&src.remove(ROW).unwrap());
    assert_eq!(prop(&promoted, CELL, "formula").as_deref(), Some("<B1>*2"));
    assert_eq!(text(&promoted, CELL), "60");
}

#[test]
fn removing_the_container_breaks_links_to_a_nested_table() {
    let src = flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell><table:table table:name="Inner"><table:table-column/><table:table-row><table:table-cell><text:p>10</text:p></table:table-cell></table:table-row></table:table></table:table-cell><table:table-cell/></table:table-row><table:table-row><table:table-cell/><table:table-cell table:formula="ooow:&lt;Inner.A1&gt;*2" office:value-type="float" office:value="20"><text:p>20</text:p></table:table-cell></table:table-row>"#,
    );
    for (remove, reader) in [
        (ROW, "/body/tbl[1]/tr[1]/tc[2]"),
        (CELL, "/body/tbl[1]/tr[2]/tc[2]"),
        (COL, "/body/tbl[1]/tr[2]/tc[1]"),
    ] {
        let edited = reopen(&src.remove(remove).unwrap());
        assert_eq!(
            prop(&edited, reader, "formula").as_deref(),
            Some("<Inner.?>*2")
        );
        assert_eq!(prop(&edited, reader, "value"), None);
        assert_eq!(text(&edited, reader), "");
    }
}

#[test]
fn columns_in_the_wrapper_of_word_can_change() {
    let wrapped = format!("<table:table-columns>{COLUMNS}</table:table-columns>");
    let row = r#"<table:table-row><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell><table:table-cell><text:p>C</text:p></table:table-cell></table:table-row>"#;
    let file = flat_table("", &wrapped, row);
    let add = NewNode::wire("column").at(Placement::Start);
    let file = reopen(&file.add(TABLE, add).unwrap().file);
    assert_eq!(text(&file, &format!("{ROW}/tc[2]")), "A");
    let file = reopen(&file.move_to(COL, Placement::End).unwrap());
    let file = reopen(&file.remove(COL).unwrap());
    assert_eq!(text(&file, CELL), "B");
    let columns = r#"<table:table-columns><table:table-column table:number-columns-repeated="3"/></table:table-columns>"#;
    assert!(flat_xml(&file).contains(columns));
}

#[test]
fn formulas_count_each_copy_of_a_repeated_cell() {
    let number = |n: u32, more: &str| {
        format!(
            r#"<table:table-cell{more} office:value-type="float" office:value="{n}"><text:p>{n}</text:p></table:table-cell>"#
        )
    };
    let rows = format!(
        "<table:table-row>{}{}</table:table-row><table:table-row>{}{}{}</table:table-row>",
        number(5, r#" table:number-columns-repeated="2""#),
        number(7, ""),
        number(7, r#" table:formula="ooow:&lt;C1&gt;""#),
        number(5, r#" table:formula="ooow:&lt;A1&gt;""#),
        number(5, r#" table:formula="ooow:&lt;B1&gt;""#)
    );
    let file = flat_table("", COLUMNS, &rows);
    let file = reopen(
        &file
            .move_to(
                "/body/tbl[1]/col[3]",
                Placement::before("/body/tbl[1]/col[2]").unwrap(),
            )
            .unwrap(),
    );
    for (col, name, value) in [(1, "<B1>", "7"), (2, "<C1>", "5"), (3, "<A1>", "5")] {
        let path = format!("{SECOND}/tc[{col}]");
        assert_eq!(prop(&file, &path, "formula").as_deref(), Some(name));
        assert_eq!(prop(&file, &path, "value").as_deref(), Some(value));
    }
}

#[test]
fn a_shifted_cell_keeps_the_format_that_its_column_gave_it() {
    let columns = r#"<table:table-column table:default-cell-style-name="A"/><table:table-column table:default-cell-style-name="B"/>"#;
    let row = "<table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row>";
    let styles = r#"<style:style style:name="A" style:family="table-cell"/><style:style style:name="B" style:family="table-cell"/>"#;
    let file = flat_table(styles, columns, &row.repeat(2));
    let xml = flat_xml(&reopen(&file.move_to(CELL, Placement::End).unwrap()));
    assert!(xml.contains(r#"<table:table-cell table:style-name="B"><text:p>b</text:p></table:table-cell><table:table-cell table:style-name="A"><text:p>a</text:p>"#));
}
