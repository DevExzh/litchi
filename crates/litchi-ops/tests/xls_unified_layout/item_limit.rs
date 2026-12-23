//! What a dump leaves out when its items exceed the batch limit.

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, create, open_bytes};
use litchi_xls::writer::book::{Book, Cell, ColumnInfo, Range, RowInfo, Sheet, Value, Xf, write};

/// Two sheets of numbers with outlined columns and empty rows of a custom
/// height. `formatted` adds number formats, quote prefixes and merges.
fn book(cells: u32, columns: u32, heights: u32, formatted: bool) -> File {
    let mut book = Book::default();
    book.styles.cell_xfs.push(Xf {
        number_format: if formatted { 2 } else { 0 },
        ..Default::default()
    });
    book.styles.cell_xfs.push(Xf {
        quote_prefix: formatted,
        ..Default::default()
    });
    for name in ["First", "Second"] {
        let mut sheet = Sheet::new(name);
        for column in 0..columns {
            sheet.columns.push(ColumnInfo {
                first: column,
                last: column,
                width: Some(15.),
                hidden: false,
                outline: 1 + (column % 2) as u8,
                collapsed: false,
                xf: Some(1),
            });
        }
        for cell in 0..cells {
            sheet.cells.push(Cell {
                row: cell / 50,
                column: cell % 50,
                xf: 2,
                value: Value::Number(cell.into()),
                formula: None,
            });
        }
        for row in 0..heights {
            let height = RowInfo {
                height: Some(400),
                ..Default::default()
            };
            sheet.rows.insert(1_000 + row, height);
        }
        if formatted {
            sheet.merges.push(Range {
                first_row: 500,
                last_row: 501,
                first_column: 60,
                last_column: 61,
            });
        }
        book.sheets.push(sheet);
    }
    open_bytes(write(&book).unwrap().package.to_bytes().unwrap()).unwrap()
}

fn json(items: &[BatchItem<'_>]) -> Vec<String> {
    let item = |item| serde_json::to_string(item).unwrap();
    items.iter().map(item).collect()
}

#[test]
fn formats_give_way_to_the_layout_at_the_item_limit() {
    // The first book fits only without the formats. The second exceeds the
    // limit by its heights, the third by its outlined columns as well.
    for (cells, outlined, heights) in [(3_000, 40, 1_880), (3_000, 40, 2_500), (4_870, 40, 5)] {
        let plain = book(cells, outlined, heights, false).dump().unwrap();
        let formatted = book(cells, outlined, heights, true);
        let dump = formatted.dump().unwrap();
        let columns = |items: &[String]| items.iter().filter(|i| i.contains("/col[")).count();
        let kept = columns(&json(dump.items()));
        assert_eq!(kept < 80, cells == 4_870, "{kept} columns");
        let rows = json(plain.items());
        let rows = rows.iter().filter(|i| i.contains("\"height\"")).count();
        assert_eq!(rows > 3_700, heights == 1_880, "{rows} heights");
        assert_eq!(json(dump.items()), json(plain.items()), "{cells} cells");
        let warnings: Vec<_> = dump.warnings().iter().map(ToString::to_string).collect();
        let expected =
            "XLS column number formats, quote prefixes, merged ranges at the batch item limit";
        let count = warnings.iter().filter(|w| w.contains(expected)).count();
        assert_eq!(count, 2, "{warnings:?}");
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().text().unwrap(), formatted.text().unwrap());
    }
    // A book with room for them keeps the formats.
    let small = book(1_000, 40, 100, true).dump().unwrap();
    assert!(
        json(small.items())
            .iter()
            .any(|item| item.contains("numberformat"))
    );
}
