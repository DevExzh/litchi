//! Structural edits of DOC tables and rows.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, NewNode, Placement, Props, create, open_bytes};

const TABLE: &str = "/body/tbl[1]";
const FIRST: &str = "/body/tbl[1]/tr[1]";
const SECOND: &str = "/body/tbl[1]/tr[2]";
const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc");

fn new_table() -> File {
    create(FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([
                    ("data", "Item,Quantity;Apples,3;Pears,5"),
                    ("colWidths", "2400,3600"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file
}

fn cell(file: &File, row: usize) -> String {
    file.get(&format!("{TABLE}/tr[{row}]/tc[1]"))
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn insert_copy_and_remove_with_exact_undo() {
    for file in [new_table(), open_bytes(WORD.to_vec()).unwrap()] {
        let original = file.to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let mut insert = BatchItem::new("add");
            insert.parent = Some(TABLE.into());
            insert.kind = Some("tr".into());
            insert.index = Some(1);
            insert.props = Some(Props::from_wire([
                ("data", "茶🍵,2"),
                ("cantSplit", "true"),
            ]));
            let mut copy = BatchItem::new("add");
            copy.parent = Some(TABLE.into());
            copy.from = Some(SECOND.into());
            copy.before = Some(FIRST.into());
            let mut remove = BatchItem::new("remove");
            remove.path = Some("/body/tbl[1]/tr[3]".into());
            let applied = file.batch(&[insert, copy, remove], mode).unwrap();
            let saved = open_bytes(applied.file().to_bytes().unwrap()).unwrap();
            assert_eq!(cell(&saved, 1), "茶🍵");
            assert_eq!(cell(&saved, 2), "Item");
            assert_eq!(cell(&saved, 3), "Apples");
            assert_eq!(cell(&saved, 4), "Pears");
            assert!(
                applied
                    .patch()
                    .inverse()
                    .apply(applied.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == original
            );
        }
        let gone = file
            .edit(|tx| {
                tx.remove(TABLE)?;
                Ok(())
            })
            .unwrap();
        assert!(
            open_bytes(gone.file().to_bytes().unwrap())
                .unwrap()
                .get(TABLE)
                .is_err()
        );
        assert!(
            gone.patch()
                .inverse()
                .apply(gone.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}

#[test]
fn add_at_either_end_and_replay() {
    let file = new_table()
        .add(TABLE, NewNode::copy_from(SECOND).at(Placement::Start))
        .unwrap()
        .file;
    let file = file
        .add(
            TABLE,
            NewNode::wire("row")
                .with_props(Props::from_wire([
                    ("height.exact", "400"),
                    ("cantSplit", "true"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(cell(replay.file(), 1), "Apples");
        assert_eq!(cell(replay.file(), 5), "");
        for key in ["height", "height.rule", "cantSplit"] {
            let row = "/body/tbl[1]/tr[5]";
            assert_eq!(property(replay.file(), row, key), property(&file, row, key));
        }
    }
}

#[test]
fn row_data_warnings_leave_valid_properties_and_invalid_values_fail() {
    use litchi_ops::{
        Code, ItemResult,
        batch::{Options, Unsupported},
    };
    let source = new_table();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let mut item = BatchItem::new("add");
        item.parent = Some(TABLE.into());
        item.kind = Some("row".into());
        for (key, bad) in [
            ("DaTa", "extra,cells,rejected"),
            ("DATA", "line\nbreak"),
            ("RowAlign", "center"),
        ] {
            for props in [
                [(key, bad), ("cantSplit", "true")],
                [("cantSplit", "true"), (key, bad)],
            ] {
                item.props = Some(Props::from_wire(props));
                let result = source
                    .batch_with(std::slice::from_ref(&item), &options)
                    .unwrap();
                let ItemResult::Applied(add) = &result.value()[0] else {
                    panic!("row was not inserted")
                };
                assert_eq!(add.warnings[0].property_wire(), Some(key));
                assert_eq!(cell(result.file(), 4), "");
                assert_eq!(
                    property(result.file(), "/body/tbl[1]/tr[4]", "cantSplit"),
                    "true"
                );
            }
        }
        item.props = Some(Props::from_wire([("height", "-1"), ("cantSplit", "true")]));
        let bad = source.batch_with(&[item], &options);
        if mode == BatchMode::Atomic {
            assert_eq!(bad.unwrap_err().code(), Code::InvalidValue);
        } else {
            let result = bad.unwrap();
            assert!(matches!(result.value()[0], ItemResult::Failed(_)));
            assert!(result.file().get("/body/tbl[1]/tr[4]").is_err());
        }
    }
}

fn property(file: &File, path: &str, name: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == name)
        .unwrap()
        .to_string()
}

#[test]
fn copies_keep_cell_format_and_edits_are_independent() {
    let cell_path = "/body/tbl[1]/tr[2]/tc[1]";
    let original = new_table()
        .set(
            cell_path,
            Props::from_wire([("bold", "true"), ("fill", "#AABBCC")]),
        )
        .unwrap();
    let copied = original
        .add(TABLE, NewNode::copy_from(SECOND).at(Placement::Start))
        .unwrap()
        .file;
    let copy = "/body/tbl[1]/tr[1]/tc[1]";
    assert_eq!(property(&copied, copy, "width"), "2400dxa");
    assert_eq!(property(&copied, copy, "bold"), "true");
    let changed = copied
        .set(copy, Props::from_wire([("fill", "#112233")]))
        .unwrap();
    assert_eq!(
        property(&changed, "/body/tbl[1]/tr[3]/tc[1]", "fill"),
        "#AABBCC"
    );
    assert_eq!(property(&changed, copy, "fill"), "#112233");
}

#[test]
fn unsafe_rows_identify_their_dependency() {
    use litchi_doc::writer::tap::{TableCell, TableRow};
    let mut builder = litchi_doc::Builder::new();
    let t = builder.add_table_in_flow(1, 2).unwrap();
    let mut cells = vec![TableCell::default(); 2];
    cells[1].merged = true;
    builder
        .set_table_row_formatting(
            t,
            0,
            TableRow {
                cells,
                ..Default::default()
            },
        )
        .unwrap();
    builder.add_paragraph("after").unwrap();
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    assert!(
        file.add(TABLE, NewNode::copy_from(FIRST))
            .unwrap_err()
            .to_string()
            .contains("horizontal merge")
    );
    let commented = include_bytes!("../../../test-data/ole/doc/commented-table.doc");
    let file = open_bytes(commented.to_vec()).unwrap();
    assert!(
        file.remove(TABLE)
            .unwrap_err()
            .to_string()
            .contains("comment")
    );
    let merged = include_bytes!("../../../test-data/ole/doc/table-merged-cells.doc");
    let file = open_bytes(merged.to_vec()).unwrap();
    assert!(
        file.remove(FIRST)
            .unwrap_err()
            .to_string()
            .contains("vertical merge")
    );
    let file = open_bytes(WORD.to_vec()).unwrap();
    assert!(
        file.add(TABLE, NewNode::copy_from("/body/tbl[1]/tr[4]"))
            .unwrap_err()
            .to_string()
            .contains("nested table")
    );
}

#[test]
fn bookmark_ending_at_the_row_mark_is_not_detached() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("p").unwrap();
    let table = builder.add_table_in_flow(2, 1).unwrap();
    builder.set_table_cell_text(table, 0, 0, "a").unwrap();
    builder.add_paragraph("after").unwrap();
    // "p\r" followed by the first row's "a" and the two terminators.
    builder.add_bookmark(litchi_doc::BookmarkEntry::new("ThroughRow", 0, 5));
    let source = builder.build().unwrap();
    let table = source.document().tables().unwrap().remove(0);
    assert_eq!(
        table.iter_rows().next().unwrap().cp_range().unwrap().end(),
        5
    );
    let file = open_bytes(source.to_bytes().unwrap()).unwrap();
    let mut add = BatchItem::new("add");
    add.parent = Some(TABLE.into());
    add.kind = Some("row".into());
    let mut remove = BatchItem::new("remove");
    remove.path = Some(FIRST.into());
    let err = file.batch(&[add, remove], BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(1));
    assert!(err.to_string().contains("bookmark"));
    assert!(file.to_bytes().unwrap() == source.to_bytes().unwrap());
}

#[test]
fn word_table_character_cache_does_not_anchor_the_row() {
    let bytes = include_bytes!("../../../test-data/ole/doc/FloatingPictures.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let text = cell(&file, 1);
    let copy = file
        .add(TABLE, NewNode::copy_from(FIRST).at(Placement::Start))
        .unwrap()
        .file;
    assert_eq!(cell(&copy, 1), text);
    let removed = copy.remove(FIRST).unwrap();
    assert_eq!(cell(&removed, 1), text);
}
