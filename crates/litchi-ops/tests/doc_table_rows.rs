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

// The builder starts each cell with a direct paragraph. Give that paragraph
// depth two so the chosen cell starts inside the nested table. Exercise both
// the builder's bell terminators and Word's nested paragraph marks.
fn nested_at_start(row: usize, column: usize, count: usize, mark: u8) -> Vec<u8> {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("before").unwrap();
    let table = builder.add_table_in_flow(3, 2).unwrap();
    builder
        .set_table_cell_paragraph_runs(
            table,
            row,
            column,
            vec![("inner".into(), Default::default())],
            litchi_doc::ParagraphFormatting {
                in_table: Some(true),
                ..Default::default()
            },
        )
        .unwrap();
    for _ in 0..count {
        builder
            .add_nested_table_in_cell(table, row, column, 1, 1)
            .unwrap()
            .set_cell_paragraph_runs(
                0,
                0,
                vec![("nest".into(), Default::default())],
                Default::default(),
            )
            .unwrap();
    }
    builder.add_paragraph("after").unwrap();
    let mut bytes = builder.build().unwrap().to_bytes().unwrap();
    // The explicit and automatic sprmPFInTable flags precede sprmPItap.
    let prefix = [0x16, 0x24, 1, 0x16, 0x24, 1, 0x49, 0x66, 1, 0, 0, 0];
    let at = bytes
        .windows(prefix.len())
        .position(|s| s == prefix)
        .unwrap();
    bytes[at + 8] = 2;
    if mark == 13 {
        for _ in 0..count {
            let at = bytes
                .windows(12)
                .position(|s| s == b"n\0e\0s\0t\0\x07\0\x07\0")
                .unwrap();
            bytes[at + 8] = mark;
            bytes[at + 10] = mark;
        }
    }
    bytes
}

#[test]
fn nested_prefix_cannot_be_left_behind_or_copied_partially() {
    use litchi_ops::{Code, ItemResult};
    for mark in [13, 7] {
        let bytes = nested_at_start(0, 0, 2, mark);
        let file = open_bytes(bytes.clone()).unwrap();
        let mut table = BatchItem::new("remove");
        table.path = Some(TABLE.into());
        let mut row = BatchItem::new("remove");
        row.path = Some(FIRST.into());
        let mut insert = BatchItem::new("add");
        insert.parent = Some(TABLE.into());
        insert.kind = Some("row".into());
        insert.index = Some(0);
        let mut copy = BatchItem::new("add");
        copy.parent = Some(TABLE.into());
        copy.from = Some(FIRST.into());
        let mut before = copy.clone();
        before.from = Some(SECOND.into());
        before.before = Some(FIRST.into());
        let items = [table, row, insert, copy, before];
        for item in &items {
            let error = file
                .batch(std::slice::from_ref(item), BatchMode::Atomic)
                .unwrap_err();
            assert!(error.message().contains("nested table"), "{error}");
        }
        let result = file.batch(&items, BatchMode::BestEffort).unwrap();
        for (i, result) in result.value().iter().enumerate() {
            let ItemResult::Failed(err) = result else {
                panic!("edit {i} split a nested table (mark {mark})")
            };
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert!(err.message().contains("nested table"), "{i} {mark} {err}");
        }
        assert!(result.file().to_bytes().unwrap() == bytes);
    }
}

#[test]
fn later_nested_rows_and_last_cells_keep_their_full_extent() {
    for (row, column) in [(1, 0), (1, 1), (2, 1)] {
        let file = open_bytes(nested_at_start(row, column, 2, 13)).unwrap();
        let path = format!("{TABLE}/tr[{}]", row + 1);
        for node in [
            NewNode::wire("row").at(Placement::before(&path).unwrap()),
            NewNode::copy_from(&path),
        ] {
            let error = file.add(TABLE, node).unwrap_err();
            assert!(error.message().contains("nested table"), "{error}");
        }
        for target in [path.as_str(), TABLE] {
            let removed = file.remove(target).unwrap();
            let package = litchi_doc::Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
            let paragraphs = package.document().paragraphs().unwrap();
            assert!(paragraphs.iter().all(|p| p.properties().table_depth() <= 1));
            assert_eq!(paragraphs.last().unwrap().text().unwrap(), "after");
        }
    }
}

#[test]
fn removing_a_row_cannot_orphan_a_following_nested_table() {
    let file = open_bytes(nested_at_start(1, 0, 1, 13)).unwrap();
    let error = file.remove(FIRST).unwrap_err();
    assert!(error.message().contains("nested table"), "{error}");

    // The same removal in the middle leaves the enclosing table open.
    let file = open_bytes(nested_at_start(2, 0, 1, 13)).unwrap();
    let removed = file.remove(SECOND).unwrap();
    let package = litchi_doc::Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
    let rows = package.document().tables().unwrap()[0].rows().unwrap();
    assert_eq!(rows.len(), 2);
    let cells = rows[1].cells().unwrap();
    assert_eq!(
        cells[0].paragraphs_including_nested()[0].text().unwrap(),
        "inner"
    );
}

#[test]
fn copy_reports_the_source_kind_before_the_destination() {
    let file = new_table();
    for parent in ["/body", TABLE] {
        let err = file
            .add(parent, NewNode::copy_from("/body/p[2]"))
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
        assert!(err.message().contains("only table rows"), "{err}");
    }
    let err = file.add("/body", NewNode::copy_from(FIRST)).unwrap_err();
    assert!(err.message().contains("under its table"), "{err}");
}

const OTHER: &str = "/body/tbl[2]";
const DRINK: &str = "/body/tbl[2]/tr[1]";

fn two_tables() -> File {
    new_table()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([
                    ("data", "Drink,Price;Tea🍵,2"),
                    ("colWidths", "2400,3600"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file
}

fn check_sequence(source: &File, items: &[BatchItem<'_>], expected: &File) {
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source
            .batch_with(
                items,
                &litchi_ops::batch::Options::new()
                    .mode(mode)
                    .unsupported(litchi_ops::batch::Unsupported::Warn),
            )
            .unwrap();
        assert!(result.file().to_bytes().unwrap() == expected.to_bytes().unwrap());
        let undone = result.patch().inverse().apply(result.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == source.to_bytes().unwrap());
    }
}

#[test]
fn move_and_swap_rows_keep_their_cells_and_formatting() {
    let source = two_tables()
        .set(
            "/body/tbl[1]/tr[2]/tc[1]",
            Props::from_wire([("fill", "#AABBCC")]),
        )
        .unwrap();
    let moved = source
        .move_to(SECOND, Placement::after(DRINK).unwrap())
        .unwrap();
    assert_eq!(cell(&moved, 2), "Pears");
    assert_eq!(
        property(&moved, "/body/tbl[2]/tr[2]/tc[1]", "fill"),
        property(&source, "/body/tbl[1]/tr[2]/tc[1]", "fill")
    );
    let swapped = moved.swap(FIRST, "/body/tbl[2]/tr[3]").unwrap();
    assert_eq!(cell(&swapped, 1), "Tea🍵");
    let mut move_row = BatchItem::new("move");
    move_row.path = Some(SECOND.into());
    move_row.to = Some(OTHER.into());
    move_row.index = Some(1);
    let mut swap = BatchItem::new("swap");
    swap.path = Some(FIRST.into());
    swap.path2 = Some("/body/tbl[2]/tr[3]".into());
    check_sequence(&source, &[move_row, swap], &swapped);
    let dump = swapped.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(cell(replay.file(), 1), "Tea🍵");
    }
}

#[test]
fn move_and_swap_within_word_table() {
    let source = open_bytes(WORD.to_vec()).unwrap();
    let moved = source.move_to(FIRST, 1usize).unwrap();
    assert_eq!(cell(&moved, 1), "Apples");
    assert_eq!(cell(&moved, 2), "Item");
    let mut item = BatchItem::new("move");
    item.path = Some(FIRST.into());
    item.after = Some(SECOND.into());
    check_sequence(&source, &[item], &moved);
    let swapped = moved.swap(SECOND, FIRST).unwrap();
    assert_eq!(cell(&swapped, 1), "Item");
    assert_eq!(cell(&swapped, 2), "Apples");
    assert_eq!(
        property(&source, FIRST, "header"),
        property(&swapped, FIRST, "header")
    );
}

#[test]
fn row_moves_refuse_bad_shapes_anchors_and_vertical_merges() {
    let different = new_table()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([("data", "Only")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    for err in [
        different.swap(FIRST, DRINK).unwrap_err(),
        different
            .move_to(FIRST, Placement::inside(OTHER).unwrap())
            .unwrap_err(),
    ] {
        assert!(err.message().contains("cell counts"), "{err}");
    }
    assert!(
        different
            .move_to(FIRST, Placement::before("/body/tbl[1]/col[1]").unwrap())
            .is_err()
    );
    let merged = include_bytes!("../../../test-data/ole/doc/table-merged-cells.doc");
    let file = open_bytes(merged.to_vec()).unwrap();
    for unchanged in [
        file.swap(FIRST, FIRST),
        file.move_to(FIRST, Placement::Start),
    ] {
        assert!(unchanged.unwrap().to_bytes().unwrap() == merged.as_slice());
    }
    let err = file.swap(FIRST, SECOND).unwrap_err();
    assert!(err.message().contains("vertical merge"), "{err}");
}

#[test]
fn moving_the_only_row_removes_its_table_and_nested_prefixes_stay_attached() {
    let doc = two_tables().remove(DRINK).unwrap();
    let moved = doc
        .move_to(DRINK, Placement::before(FIRST).unwrap())
        .unwrap();
    assert_eq!(cell(&moved, 1), "Tea🍵");
    assert!(moved.get(OTHER).is_err());
    for row in [0, 1] {
        let doc = open_bytes(nested_at_start(row, 0, 1, 13)).unwrap();
        for err in [
            doc.move_to(FIRST, Placement::End).unwrap_err(),
            doc.move_to(SECOND, Placement::Start).unwrap_err(),
            doc.swap(FIRST, SECOND).unwrap_err(),
        ] {
            assert!(err.message().contains("nested table"), "{err}");
        }
    }
}

#[test]
fn whole_tables_keep_their_rows_and_the_paragraphs_between_them() {
    let source = two_tables()
        .set("/body/p[2]", Props::from_wire([("text", "Between")]))
        .unwrap()
        .add(
            "/body/p[2]",
            NewNode::wire("footnote")
                .with_props(Props::from_wire([("text", "Note")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let swapped = source.swap(TABLE, OTHER).unwrap();
    let moved = swapped
        .move_to(OTHER, Placement::before(TABLE).unwrap())
        .unwrap();
    assert_eq!(cell(&swapped, 1), "Drink");
    assert_eq!(cell(&moved, 1), "Item");
    assert_eq!(cell(&moved, 3), "Pears");
    assert_eq!(property(&moved, OTHER, "rows"), "2");
    for file in [&source, &swapped, &moved] {
        assert_eq!(
            file.get("/footnote[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Note"
        );
    }
    let mut swap = BatchItem::new("swap");
    swap.path = Some(TABLE.into());
    swap.path2 = Some(OTHER.into());
    let mut place = BatchItem::new("move");
    place.path = Some(OTHER.into());
    place.before = Some(TABLE.into());
    check_sequence(&source, &[swap, place], &moved);
    let end = moved.move_to(TABLE, Placement::End).unwrap();
    assert_eq!(cell(&end, 1), "Drink");
    assert_eq!(property(&end, OTHER, "rows"), "3");
}

#[test]
fn word_tables_move_by_body_block_or_sibling() {
    let bytes = include_bytes!("../../../test-data/word/tables/position-and-width.doc");
    let source = open_bytes(bytes.to_vec()).unwrap();
    let moved = source.move_to(OTHER, 0usize).unwrap();
    let mut item = BatchItem::new("move");
    item.path = Some(OTHER.into());
    item.before = Some("/body/p[1]".into());
    check_sequence(&source, &[item], &moved);
    assert_eq!(cell(&moved, 1), "Rich text");
    let swapped = moved.swap(TABLE, "/body/tbl[3]").unwrap();
    assert_eq!(cell(&swapped, 1), "One");
    let original = open_bytes(WORD.to_vec()).unwrap();
    let after = original
        .move_to(TABLE, Placement::after("/body/p[7]").unwrap())
        .unwrap();
    assert_eq!(cell(&after, 4), "Tea");
    assert!(after.get("/section[2]").is_ok());
    let commented = include_bytes!("../../../test-data/ole/doc/commented-table.doc");
    let file = open_bytes(commented.to_vec()).unwrap();
    let err = file.move_to(TABLE, Placement::End).unwrap_err();
    assert!(err.message().contains("comment"), "{err}");
}

#[test]
fn move_ranges_count_remaining_siblings() {
    let doc = two_tables();
    for (node, place, last) in [
        (FIRST, Placement::Position(litchi_core::Position::new(9)), 2),
        (
            FIRST,
            Placement::inside_at(OTHER, litchi_core::Position::new(9)).unwrap(),
            2,
        ),
        (TABLE, Placement::Position(litchi_core::Position::new(9)), 4),
    ] {
        let e = doc.move_to(node, place).unwrap_err();
        assert_eq!(e.code(), litchi_ops::Code::OutOfRange);
        assert!(e.message().contains(&format!("0 to {last}")), "{e}");
    }
}

#[test]
fn swapping_a_paragraph_and_table_has_one_diagnostic() {
    let doc = two_tables();
    for target in [TABLE, FIRST] {
        let forward = doc.swap(target, "/body/p[1]").unwrap_err();
        let reverse = doc.swap("/body/p[1]", target).unwrap_err();
        assert_eq!(forward.code(), reverse.code());
        assert_eq!(forward.message(), reverse.message());
    }
}

#[test]
fn transferred_word_rows_use_the_target_table_position() {
    let bytes = include_bytes!("../../../test-data/word/tables/position-and-width.doc");
    let doc = open_bytes(bytes.to_vec()).unwrap();
    for (from, to, floating) in [(FIRST, OTHER, false), (DRINK, TABLE, true)] {
        let moved = doc.move_to(from, Placement::inside(to).unwrap()).unwrap();
        let saved = litchi_doc::Package::from_bytes(&moved.to_bytes().unwrap()).unwrap();
        let tables = saved.document().tables().unwrap();
        let target = &tables[0];
        assert_eq!(target.iter_rows().len(), 2);
        for row in target.iter_rows() {
            assert_eq!(row.properties().unwrap().positioning.is_some(), floating);
        }
    }
}

fn placed_tables() -> File {
    use litchi_doc::parts::tap::{
        TableHorizontalAnchor, TableHorizontalPosition, TablePositioning, TableVerticalAnchor,
        TableVerticalPosition,
    };
    use litchi_doc::writer::tap::{TableCell, TableRow};
    let mut builder = litchi_doc::Builder::new();
    for i in 0..5 {
        let table = builder.add_table_in_flow(3, 1).unwrap();
        for row in 0..3 {
            let mut fmt = TableRow {
                cells: vec![TableCell {
                    width: 1400,
                    ..Default::default()
                }],
                right_to_left: i == 1 || i == 4,
                ..Default::default()
            };
            if i >= 2 {
                fmt.positioning = Some(TablePositioning {
                    vertical_anchor: TableVerticalAnchor::Paragraph,
                    horizontal_anchor: TableHorizontalAnchor::Page,
                });
                fmt.horizontal_position = TableHorizontalPosition::Offset(i * 100);
                fmt.vertical_position = TableVerticalPosition::Offset(i * 200);
                fmt.distance_from_text_left = i as u16 * 10;
                fmt.allow_overlap = i == 2;
            }
            builder.set_table_row_formatting(table, row, fmt).unwrap();
            builder
                .set_table_cell_text(table, row, 0, &format!("{i}/{row}"))
                .unwrap();
        }
        builder.add_paragraph("gap").unwrap();
    }
    open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn check_placement(file: &File) {
    let package = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let tables = package.document().tables().unwrap();
    assert_eq!(tables.len(), 5);
    for (i, t) in tables.iter().enumerate() {
        for r in t.iter_rows() {
            let p = r.properties().unwrap();
            assert_eq!(p.right_to_left, i == 1 || i == 4, "table {i}");
            assert_eq!(p.positioning.is_some(), i >= 2, "table {i}");
            if i >= 2 {
                assert_eq!(
                    p.horizontal_position,
                    litchi_doc::parts::tap::TableHorizontalPosition::Offset(i as i16 * 100)
                );
                assert_eq!(
                    p.vertical_position,
                    litchi_doc::parts::tap::TableVerticalPosition::Offset(i as i16 * 200)
                );
                assert_eq!(p.distance_from_text_left, i as u16 * 10);
                assert_eq!(p.allow_overlap, i == 2);
            }
        }
    }
}

#[test]
fn moved_and_swapped_rows_follow_destination_position_and_direction() {
    let doc = placed_tables();
    check_placement(&doc);
    for i in 1..=5 {
        let src = format!("/body/tbl[{i}]/tr[2]");
        for j in (1..=5).filter(|j| *j != i) {
            let dst = format!("/body/tbl[{j}]");
            for (at, slot) in [(0, 1), (1, 2), (3, 3)] {
                let place = Placement::inside_at(&dst, litchi_core::Position::new(at)).unwrap();
                let moved = doc.move_to(&src, place).unwrap();
                check_placement(&moved);
                let swapped = doc.swap(&src, &format!("{dst}/tr[{slot}]")).unwrap();
                check_placement(&swapped);
            }
        }
    }
}

#[test]
fn rows_take_the_destination_word_table_style() {
    let mut doc = open_bytes(WORD.to_vec()).unwrap();
    for style in ["TableGrid", "GridTable2Accent1"] {
        let added = doc
            .add(
                "/body",
                NewNode::wire("table")
                    .with_props(Props::from_wire([("data", "One,Two;Three,Four")]))
                    .unwrap(),
            )
            .unwrap();
        doc = added
            .file
            .set(
                added.path.to_string().as_str(),
                Props::from_wire([("style", style)]),
            )
            .unwrap();
    }
    let styles = |doc: &File| {
        let file = litchi_doc::Package::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        file.document()
            .tables()
            .unwrap()
            .iter()
            .skip(1)
            .map(|t| {
                t.iter_rows()
                    .map(|r| r.properties().unwrap().table_style_index.unwrap())
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>()
    };
    let old = styles(&doc);
    assert_ne!(old[0][0], old[1][0]);
    let swapped = doc.swap(DRINK, "/body/tbl[3]/tr[2]").unwrap();
    assert_eq!(styles(&swapped), old);
}
#[test]
fn copied_word_rows_use_the_target_table_position() {
    let bytes = include_bytes!("../../../test-data/word/tables/position-and-width.doc");
    let doc = open_bytes(bytes.to_vec()).unwrap();
    let copy = doc
        .add(TABLE, NewNode::copy_from(DRINK).at(Placement::Start))
        .unwrap()
        .file;
    let saved = litchi_doc::Package::from_bytes(&copy.to_bytes().unwrap()).unwrap();
    assert!(
        saved.document().tables().unwrap()[0]
            .iter_rows()
            .all(|row| row.properties().unwrap().positioning.is_some())
    );
}

#[test]
fn copied_rows_follow_destination_position_and_direction() {
    let doc = placed_tables();
    for i in 1..=5 {
        let src = format!("/body/tbl[{i}]/tr[2]");
        for j in (1..=5).filter(|j| *j != i) {
            let dst = format!("/body/tbl[{j}]");
            for index in [0, 1, 3] {
                let added = doc
                    .add(
                        &dst,
                        NewNode::copy_from(&src)
                            .at(Placement::Position(litchi_core::Position::new(index))),
                    )
                    .unwrap();
                check_placement(&added.file);
            }
        }
    }
}

#[test]
fn transferred_cell_paragraphs_match_word_table_frames() {
    let bytes = include_bytes!("../../../test-data/word/tables/position-and-width.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    for saved in [
        file.move_to(FIRST, Placement::inside(OTHER).unwrap())
            .unwrap(),
        file.move_to(DRINK, Placement::inside(TABLE).unwrap())
            .unwrap(),
        file.swap(FIRST, DRINK).unwrap(),
        file.add(OTHER, NewNode::copy_from(FIRST)).unwrap().file,
        file.add(TABLE, NewNode::copy_from(DRINK)).unwrap().file,
    ] {
        let package = litchi_doc::Package::from_bytes(&saved.to_bytes().unwrap()).unwrap();
        for table in package.document().tables().unwrap() {
            for row in table.iter_rows() {
                let floating = row.properties().unwrap().positioning.is_some();
                for cell in row.cells().unwrap() {
                    for p in cell.paragraphs().unwrap() {
                        let format = p.properties();
                        assert_eq!(
                            format.frame_anchor.is_some(),
                            floating,
                            "{}",
                            cell.text().unwrap()
                        );
                        assert_eq!(format.frame_horizontal_position.is_some(), floating);
                        assert_eq!(format.frame_vertical_position.is_some(), floating);
                        assert_eq!(format.text_wrap.is_some(), floating);
                    }
                }
            }
        }
    }
}

#[test]
fn equal_row_marks_do_not_hide_different_cell_frames() {
    let mut bytes =
        include_bytes!("../../../test-data/word/tables/position-and-width.doc").to_vec();
    // Leave the frame only on the cell paragraphs. Replace the Pc and
    // offsets in both row layouts with neutral header, height and gap values.
    let position = [0x0d, 0x36, 0x90, 0x0e, 0x94, 0xd1, 7, 0x0f, 0x94, 0xa1, 15];
    for _ in 0..2 {
        let i = bytes
            .windows(position.len())
            .position(|s| s == position)
            .unwrap();
        bytes[i..i + position.len()].copy_from_slice(&[4, 0x34, 0, 7, 0x94, 0, 0, 2, 0x96, 0, 0]);
    }
    let doc = open_bytes(bytes).unwrap();
    let moved = doc
        .move_to(FIRST, Placement::inside(OTHER).unwrap())
        .unwrap();
    let package = litchi_doc::Package::from_bytes(&moved.to_bytes().unwrap()).unwrap();
    for row in package.document().tables().unwrap()[0].iter_rows() {
        for cell in row.cells().unwrap() {
            assert!(
                cell.paragraphs().unwrap()[0]
                    .properties()
                    .frame_anchor
                    .is_none()
            );
        }
    }
}
