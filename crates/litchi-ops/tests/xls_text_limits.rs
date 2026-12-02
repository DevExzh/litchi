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

/// Two worksheets: a small one held densely, then one whose used range
/// crosses the cell budget, which makes the whole workbook sparse; the cell
/// text is escaped. The same holds on both XLS open routes, and for the
/// XLSX and XLSB conversions of the workbook (the XLSB path route through
/// the fallback of its native dense text).
#[test]
fn a_later_sheet_past_the_budget_makes_held_sheets_sparse() {
    use litchi_xls::writer::book::{Book, Cell, RichText, Sheet, Value};
    let cell = |row, column, value| Cell {
        row,
        column,
        xf: 0,
        value,
        formula: None,
    };
    let mut small = Sheet::new("Small");
    small.cells = vec![
        cell(0, 0, Value::Number(1.0)),
        cell(0, 1, Value::Text(RichText::plain("a\tb\nc\\d"))),
    ];
    let mut grid = Sheet::new("Grid");
    grid.cells = vec![
        cell(0, 0, Value::Number(2.0)),
        cell(65_535, 255, Value::Number(3.0)),
    ];
    let book = Book {
        sheets: vec![small, grid],
        ..Book::default()
    };
    let bytes = litchi_xls::writer::book::write(&book)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let expected = "'Small'!A1\t1\n'Small'!B1\ta\\tb\\nc\\\\d\n'Grid'!A1\t2\n'Grid'!IV65536\t3\n";
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("two.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [open_bytes(bytes.clone()).unwrap(), open(&path).unwrap()] {
        assert_eq!(file.text().unwrap(), expected);
    }

    #[cfg(all(feature = "conversion", feature = "xlsx", feature = "xlsb"))]
    {
        let source = open_bytes(bytes).unwrap();
        let xlsx = source
            .convert_to(litchi_core::FileFormat::Xlsx)
            .unwrap()
            .output;
        assert_eq!(open_bytes(xlsx).unwrap().text().unwrap(), expected);
        let xlsb = source
            .convert_to(litchi_core::FileFormat::Xlsb)
            .unwrap()
            .output;
        let xlsb_path = directory.path().join("two.xlsb");
        std::fs::write(&xlsb_path, &xlsb).unwrap();
        assert_eq!(open_bytes(xlsb).unwrap().text().unwrap(), expected);
        assert_eq!(open(&xlsb_path).unwrap().text().unwrap(), expected);
    }
}
