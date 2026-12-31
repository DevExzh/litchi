//! BIFF8 worksheet defaults and header and footer sections.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Props, create, open_bytes};

const SHEET: &str = "/Sheet1";

fn read(book: &File, path: &str, key: &str) -> Option<String> {
    book.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn sheet_values_survive_reopen_undo_and_replay() {
    let existing = include_bytes!("../../../test-data/ole/xls/SimpleWithPrintArea.xls");
    for original in [
        create(FileFormat::Xls).unwrap(),
        open_bytes(existing.to_vec()).unwrap(),
    ] {
        let props = [
            ("defaultRowHeight", "21pt"),
            ("defaultColWidth", "15.5"),
            ("header.left", "R&&D"),
            ("header.center", "&P"),
            ("firstFooter.right", "封面"),
            ("evenHeader.left", "Back"),
        ];
        let before = original.to_bytes().unwrap();
        let commit = original
            .edit(|e| e.set(SHEET, Props::from_wire(props)))
            .unwrap();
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
        let bytes = commit.file().to_bytes().unwrap();
        let book = open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            book.set(SHEET, Props::from_wire(props.into_iter().rev()))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for (key, value) in props {
            assert_eq!(read(&book, SHEET, key).as_deref(), Some(value), "{key}");
            if book.get("/Sheet2").is_ok() {
                assert_eq!(read(&book, "/Sheet2", key), read(&original, "/Sheet2", key));
            }
        }
        for selector in [
            "sheet[defaultRowHeight=21pt]",
            "sheet[defaultColWidth=15.5]",
            "sheet[evenHeader.left=Back]",
        ] {
            assert_eq!(book.query(selector).unwrap().count(), 1, "{selector}");
        }
        let dump = book.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for (key, value) in props {
                assert_eq!(
                    read(replay.file(), SHEET, key).as_deref(),
                    Some(value),
                    "{key}"
                );
            }
        }
    }
}

#[test]
fn clearing_height_uses_the_staged_default_without_unhiding() {
    let row = "/Sheet1/row[3]";
    let book = create(FileFormat::Xls)
        .unwrap()
        .set(
            row,
            Props::from_wire([("height", "28pt"), ("hidden", "true")]),
        )
        .unwrap()
        .set(SHEET, Props::from_wire([("defaultRowHeight", "18pt")]))
        .unwrap();
    assert_eq!(read(&book, row, "height").as_deref(), Some("28pt"));
    let cleared = book
        .set(
            row,
            Props::from_wire([("height", litchi_ops::PropValue::Null)]),
        )
        .unwrap();
    assert_eq!(read(&cleared, row, "height").as_deref(), Some("18pt"));
    assert_eq!(read(&cleared, row, "customHeight"), None);
    assert_eq!(read(&cleared, row, "hidden").as_deref(), Some("true"));
    assert_eq!(
        cleared
            .set(row, Props::from_wire([("height", "auto")]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        cleared.to_bytes().unwrap()
    );
}

#[test]
fn section_edits_keep_other_fields_and_reject_overlaps_in_either_order() {
    let book = create(FileFormat::Xls)
        .unwrap()
        .set(
            SHEET,
            Props::from_wire([("header", "Title&R&\"X&L,Regular\"&&L")]),
        )
        .unwrap();
    for reverse in [false, true] {
        let mut pair = [("header.left", "Doc"), ("header.center", "Title")];
        if reverse {
            pair.reverse();
        }
        let result = book.set(SHEET, Props::from_wire(pair)).unwrap();
        assert_eq!(
            read(&result, SHEET, "header.right").as_deref(),
            Some("&\"X&L,Regular\"&&L")
        );
        assert_eq!(
            read(&result, SHEET, "header.center").as_deref(),
            Some("Title")
        );
        for mut conflict in [
            [("header", "Text"), ("header.left", "Left")],
            [("evenFooter", "Other"), ("evenFooter.right", "Right")],
            [("defaultColumnWidth", "15"), ("defaultColWidth", "20")],
        ] {
            if reverse {
                conflict.reverse();
            }
            assert!(book.set(SHEET, Props::from_wire(conflict)).is_err());
        }
    }
}

#[test]
fn batch_round_trip_compares_against_the_previous_command() {
    let first = [
        ("defaultRowHeight", "24pt"),
        ("defaultColWidth", "17"),
        ("header.left", "A"),
        ("firstHeader", "&RFirst"),
        ("evenFooter.center", "C"),
    ];
    let second = [
        ("defaultRowHeight", "18pt"),
        ("defaultColWidth", "19"),
        ("header.left", "B"),
        ("firstHeader", "&LBack"),
        ("evenFooter.center", "D"),
    ];
    let book = create(FileFormat::Xls)
        .unwrap()
        .set(SHEET, Props::from_wire(first))
        .unwrap();
    let commands = [second, first].map(|fields| {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(SHEET.into());
        item.props = Some(Props::from_wire(fields));
        item
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = book.batch(&commands, mode).unwrap();
        for (key, value) in first {
            assert_eq!(
                read(result.file(), SHEET, key).as_deref(),
                Some(value),
                "{key}"
            );
        }
    }
}

#[test]
fn excel_page_text_after_the_cell_table_is_updated_in_place() {
    let input =
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls");
    let book = open_bytes(input.to_vec()).unwrap();
    let path = "/sheet[1]";
    let height = read(&book, path, "defaultRowHeight").unwrap();
    assert_eq!(
        book.set(
            path,
            Props::from_wire([("defaultRowHeight", height.as_str())])
        )
        .unwrap()
        .to_bytes()
        .unwrap(),
        input
    );
    let updated = book
        .set(
            path,
            Props::from_wire([("firstHeader.left", "One"), ("tabColor", "0055ff")]),
        )
        .unwrap();
    let bytes = updated.to_bytes().unwrap();
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(&bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut at = 0;
    let mut records = 0;
    while let Some(header) = stream.get(at..at + 4) {
        let n = usize::from(u16::from_le_bytes([header[2], header[3]]));
        if header[..2] == [0x9c, 0x08] {
            records += 1;
            assert_eq!(&stream[at + 4 + 28..at + 4 + 30], &[0x36, 0x33]);
        }
        at += 4 + n;
    }
    assert_eq!(records, 1);
    assert_eq!(
        read(&open_bytes(bytes).unwrap(), path, "firstHeader.left").as_deref(),
        Some("One")
    );
}

#[test]
fn new_cells_inherit_sizes_without_resizing_existing_rows() {
    let original = create(FileFormat::Xls)
        .unwrap()
        .set("/Sheet1/A1", Props::from_wire([("value", "stored")]))
        .unwrap()
        .set(
            SHEET,
            Props::from_wire([("defaultRowHeight", "22.5pt"), ("defaultColWidth", "20")]),
        )
        .unwrap();
    let commit = original
        .edit(|e| {
            e.set("/Sheet1/A2", Props::from_wire([("value", "new")]))?;
            e.set("/Sheet1/B3", Props::from_wire([("formula", "1+1")]))?;
            e.set("/Sheet1/col[C]", Props::from_wire([("hidden", "true")]))
        })
        .unwrap();
    let edited = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        read(&edited, "/Sheet1/row[1]", "height").as_deref(),
        Some("12.75pt")
    );
    for row in ["/Sheet1/row[2]", "/Sheet1/row[3]"] {
        assert_eq!(read(&edited, row, "height").as_deref(), Some("22.5pt"));
    }
    assert_eq!(
        read(&edited, "/Sheet1/col[C]", "width").as_deref(),
        Some("20")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original.to_bytes().unwrap()
    );
}

#[test]
fn replay_preserves_automatic_height_on_a_populated_row() {
    let row = "/Sheet1/row[4]";
    let file = create(FileFormat::Xls)
        .unwrap()
        .set(SHEET, Props::from_wire([("defaultRowHeight", "21pt")]))
        .unwrap()
        .set("/Sheet1/B4", Props::from_wire([("value", 4)]))
        .unwrap()
        .set(row, Props::from_wire([("height", "auto")]))
        .unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(read(replay.file(), row, "customHeight"), None);
        assert_eq!(
            read(replay.file(), SHEET, "defaultRowHeight").as_deref(),
            Some("21pt")
        );
    }
}
