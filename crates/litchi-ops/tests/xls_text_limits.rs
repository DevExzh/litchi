//! Fixed XLS reader limits surface as typed limit errors on every open
//! route.
#![cfg(feature = "xls")]

use litchi_ops::{Code, open, open_bytes};

/// A workbook whose text exceeds the text-output limit is refused as a
/// limit on the bytes route too, as on the path route.
#[test]
fn the_text_output_limit_is_a_typed_limit_on_every_route() {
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
        let error = file.text().unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded, "{error}");
        // The error names the used range and points at the stored cells;
        // the text limit is no open option to raise.
        assert!(error.message().contains("A1:IV65536"), "{error}");
        assert!(error.message().contains("\"Grid\""), "{error}");
        let suggestion = error.suggestion().unwrap_or_default();
        assert!(suggestion.contains("Worksheet::cells"), "{error}");
        assert!(!suggestion.contains("open options"), "{error}");
    }
}
