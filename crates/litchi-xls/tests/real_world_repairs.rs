//! Real-world Excel 97-2003 workbooks whose deviations Excel and LibreOffice
//! read past open with their repairs recorded.

use litchi_xls::{Defect, Package, WorkbookDefect, WorksheetDefect};

fn open(name: &str) -> Package {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/xls")
        .join(name);
    Package::from_bytes(&std::fs::read(path).unwrap()).unwrap()
}

fn count(package: &Package, defect: impl Into<Defect>) -> usize {
    package.workbook().tolerance_report().unwrap().count(defect)
}

/// The query tables' `SXAddl` records are not PivotTable records, so
/// nothing is left out.
#[test]
fn query_table_records_are_not_read_as_pivot_tables() {
    let package = open("613690.xls");
    assert_eq!(count(&package, WorksheetDefect::PivotTableUnreadable), 0);
    assert!(!package.workbook().text().unwrap().is_empty());
}

#[test]
fn an_odbc_pivot_cache_reads_its_calculated_fields_and_saved_rows() {
    let package = open("790521.xls");
    assert_eq!(count(&package, WorkbookDefect::PivotCacheUnreadable), 0);
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    let cache = &reader.pivot_caches()[0];
    assert_eq!(cache.fields().len(), 9);
    assert_eq!(
        cache
            .fields()
            .iter()
            .filter(|f| !f.formula_records().is_empty())
            .count(),
        2
    );
    assert_eq!(cache.rows().len(), 3415);
}

#[test]
fn a_dialog_sheet_reads_as_one() {
    let package = open("980710.xls");
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    let dialogs = (0..reader.sheets().len())
        .filter_map(|index| reader.xls_worksheet(index).ok())
        .filter(|sheet| sheet.layout().is_dialog_sheet())
        .count();
    assert!(dialogs >= 1);
}

#[test]
fn a_book_ext_that_does_not_frame_is_left_out() {
    let package = open("192300.xls");
    assert_eq!(count(&package, WorkbookDefect::BookExtUnreadable), 1);
}

#[test]
fn notes_with_an_empty_author_read() {
    let package = open("631641.xls");
    assert!(count(&package, WorksheetDefect::NoteAuthor) >= 1);
}
