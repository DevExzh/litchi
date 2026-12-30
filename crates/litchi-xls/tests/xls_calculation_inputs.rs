//! Workbook settings and row visibility can change a formula's value.
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::Package;
use litchi_xls::writer::book::{self, Book, Cell, Formula, Sheet, Value};

fn source() -> Package {
    let mut sheet = Sheet::new("Data");
    for (row, value) in [3., 4., 5.].into_iter().enumerate() {
        sheet.cells.push(Cell {
            row: row as u32,
            column: 0,
            xf: 0,
            value: Value::Number(value),
            formula: None,
        });
    }
    for (row, (expr, value)) in [
        ("SUBTOTAL(109,A1:A3)", 12.),
        ("SUBTOTAL(9,A1:A3)", 12.),
        ("B1*2", 24.),
        ("DATE(2020,3,1)", 43891.),
        ("YEAR(40000)", 2009.),
        ("B4+1", 43892.),
        ("SUM(A1:A3)", 12.),
        ("SUBTOTAL(109,A3:A4)", 5.),
    ]
    .into_iter()
    .enumerate()
    {
        sheet.cells.push(Cell {
            row: row as u32,
            column: 1,
            xf: 0,
            value: Value::Number(value),
            formula: Some(Box::new(Formula::parse(expr).unwrap())),
        });
    }
    book::write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap()
    .package
}

fn check(book: &Package, expired: &[u32]) {
    let sheet = book.reader_ref().unwrap().xls_worksheet(0).unwrap();
    for (row, n) in [12., 12., 24., 43891., 2009., 43892., 12., 5.]
        .into_iter()
        .enumerate()
    {
        let row = row as u32;
        let cell = sheet.get_cell(row, 1).unwrap();
        if expired.contains(&row) {
            assert_eq!(cell.value(), &CellValue::Empty, "B{}", row + 1);
            assert!(cell.formula_metadata().unwrap().always_calculate());
        } else {
            assert_eq!(cell.value(), &CellValue::Float(n), "B{}", row + 1);
        }
    }
}

#[test]
fn date_system_change_follows_date_formulas_and_readers() {
    let book = source();
    let mut edit = book.edit_sheet_features().unwrap();
    edit.set_date_1904(true).unwrap();
    check(edit.commit().unwrap().package(), &[3, 4, 5]);
}

#[test]
fn hiding_a_row_only_changes_subtotals_that_skip_it() {
    let src = source();
    let mut edit = src.edit().unwrap();
    edit.set_row_hidden(0, 1, true).unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    check(&target, &[0, 2]);
    let reverted = target
        .apply_semantic(patch.inverse().semantic())
        .unwrap()
        .into_package();
    check(&reverted, &[]);
}
