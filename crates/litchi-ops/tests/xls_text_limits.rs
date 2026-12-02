//! A sparse XLS whose used range is past the text cell budget reads as
//! sparse text on every open route, and its dense layout is a typed limit.
#![cfg(feature = "xls")]

use litchi_ops::{Code, open, open_bytes};

/// A workbook whose dense text exceeds the text-output limit reads as
/// sparse text on the bytes route and the path route alike.
#[test]
fn the_text_output_limit_selects_sparse_text_on_every_route() {
    use litchi_core::text_output::{SheetTextLayout, TextOutputOptions};
    use litchi_xls::writer::book::{Book, Cell, Sheet, Value};
    let cell = |row, column| Cell {
        row,
        column,
        xf: 0,
        value: Value::Number(1.0),
        formula: None,
    };
    let mut sheet = Sheet::new("Grid");
    sheet.cells = vec![cell(0, 0), cell(65_535, 255)];
    let book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("grid.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [open_bytes(bytes).unwrap(), open(&path).unwrap()] {
        assert_eq!(file.text().unwrap(), "'Grid'!A1\t1\n'Grid'!IV65536\t1\n");
        let mut output = Vec::new();
        let dense = TextOutputOptions::default().with_sheet_layout(SheetTextLayout::Dense);
        let error = file.text_to(&mut output, dense).unwrap_err();
        let code = match &error {
            litchi_core::TextOutputError::Document { source, .. } => source.code(),
            _ => Code::LimitExceeded,
        };
        assert_eq!(code, Code::LimitExceeded, "{error}");
        assert!(output.is_empty(), "{error}");
    }
}
