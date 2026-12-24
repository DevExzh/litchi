use std::fs::File;
use std::io::Cursor;

use litchi_xls::raw::Reader;
use litchi_xls::writer::book::{self, Book, Cell, RichText, Run, Sheet, Value};
use litchi_xls::{Package, cell_values, sheet_features::edit::CellAppearance};

#[test]
fn parses_poi_simple_shared_string_index() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/Simple.xls"
    );
    let workbook = Reader::new(File::open(path).unwrap()).unwrap();
    let index = workbook.shared_string_index().unwrap().unwrap();
    assert_eq!(index.unique_string_count(), 1);
    assert_eq!(index.strings_per_bucket(), 8);
    assert_eq!(index.buckets().len(), 1);
    let bucket = index.bucket_for_string(0).unwrap();
    assert_eq!(bucket.stream_position(), 1_420);
    assert_eq!(bucket.record_offset(), 12);
    assert_eq!(bucket.record_position(), 1_408);
}

fn written(count: u32) -> Package {
    let mut sheets = vec![Sheet::new("First"), Sheet::new("Second")];
    for row in 0..count {
        let text = if row == 1 {
            // Two character continuations, then rich runs. The next string
            // stays aligned to eight bytes, as do the five-digit entries.
            RichText {
                text: "x".repeat(16_445),
                runs: vec![Run { start: 0, font: 0 }],
            }
        } else {
            RichText::plain(format!("{row:05}"))
        };
        sheets[usize::from(row >= count.div_ceil(2))]
            .cells
            .push(Cell {
                row,
                column: 0,
                xf: 0,
                value: Value::Text(text),
                formula: None,
            });
    }
    book::write(&Book {
        sheets,
        ..Book::default()
    })
    .unwrap()
    .package
}

fn check_index(package: &Package, count: u32, stride: u16) {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(package.to_bytes().unwrap()), Default::default())
            .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let reader = package.reader_ref().unwrap();
    let index = reader.shared_string_index().unwrap().unwrap();
    assert_eq!(index.unique_string_count(), count);
    assert_eq!(index.strings_per_bucket(), stride);
    assert_eq!(
        index.buckets().len(),
        count.div_ceil(u32::from(stride)) as usize
    );
    for (i, bucket) in index.buckets().iter().enumerate() {
        let start = bucket.record_position() as usize;
        let at = bucket.stream_position() as usize;
        assert_eq!(
            stream[start..start + 2],
            [if i == 0 { 0xfc } else { 0x3c }, 0]
        );
        let len = u16::from_le_bytes(stream[start + 2..start + 4].try_into().unwrap());
        assert!(at + 8 <= start + 4 + usize::from(len));
        let expected = format!("{:05}", i * usize::from(stride));
        assert_eq!(stream[at..at + 3], [5, 0, 0]);
        assert_eq!(&stream[at + 3..at + 8], expected.as_bytes());
    }
}

#[test]
fn indexes_unique_strings_across_record_and_bucket_boundaries() {
    for (count, stride) in [
        (0, 8),
        (1, 8),
        (8, 8),
        (1023, 8),
        (1024, 9),
        (1025, 9),
        (8200, 65),
        (20000, 157),
    ] {
        check_index(&written(count), count, stride);
    }
}

#[test]
fn new_workbook_supports_format_then_value_edits() {
    let package = written(20_000);
    let cell = cell_values::Reference::new(0, 0).unwrap();
    let mut format = CellAppearance::default();
    format.font.bold = Some(true);
    let mut edit = package.edit_sheet_features().unwrap();
    edit.set_cell_appearance(&[(0, cell)], &format).unwrap();
    let formatted = edit.commit().unwrap().into_package();
    check_index(&formatted, 20_000, 157);
    let mut edit = formatted.edit().unwrap();
    edit.set_value("First", cell, cell_values::Value::Text("changed".into()))
        .unwrap();
    check_index(&edit.commit().unwrap().into_package(), 20_001, 157);
}
