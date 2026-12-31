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
fn cell_shifts_leave_other_rows_alone_and_invalidate_formula_readers() {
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
    assert_eq!(prop(&file, &total, "value"), None);
    let file = reopen(&file.move_to(CELL, Placement::End).unwrap());
    assert_eq!(text(&file, CELL), first);
    let file = reopen(&file.remove(CELL).unwrap());
    assert_eq!(text(&file, &format!("{ROW}/tc[2]")), "Label");
    assert_eq!(text(&file, &format!("{SECOND}/tc[1]")), "Cell 3 (bold)");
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
    assert_eq!(flat_xml(&moved).matches("<text:span>A</text:span>").count(), 1);
    assert_eq!(text(&moved, &format!("{SECOND}/tc[1]")), "E");
    assert_eq!(text(&moved, &format!("{last}/tc[3]")), "D");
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
