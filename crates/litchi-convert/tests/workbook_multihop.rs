//! Typed workbook conversion routes that cross the BIFF12 column model.

#![cfg(feature = "sheet")]

mod common;

use common::sheet::book;
use litchi_convert::{Category, FileFormat, OnLoss, Options, Reason, TargetLimit, convert};
use litchi_core::sheet::{Cell as _, CellValue};

fn wide_xlsx() -> Vec<u8> {
    use litchi_xlsx::authoring::{self, Cell, ColumnInfo, RichText, Sheet, Value, Workbook, Xf};

    let mut sheet = Sheet::new("Wide");
    sheet.columns.push(ColumnInfo {
        first: 0,
        last: 16_383,
        width: Some(3.125),
        hidden: false,
        outline: 0,
        collapsed: false,
        xf: None,
    });
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: Value::Text(0),
        formula: None,
    });
    let mut workbook = Workbook {
        sheets: vec![sheet],
        strings: vec![RichText::plain("kept")],
        ..Workbook::default()
    };
    workbook.styles.cell_xfs.push(Xf::default());
    authoring::write(&workbook, &authoring::Options::default()).expect("write wide XLSX")
}

fn assert_xls_reopens(bytes: &[u8]) {
    let package = litchi_xls::Package::from_bytes(bytes).expect("XLS output reopens");
    let report = package
        .workbook()
        .tolerance_report()
        .expect("XLS tolerance report");
    assert!(
        report.is_clean(),
        "XLS output has tolerance defects: {report:?}"
    );
}

fn assert_column_limit_finding(converted: &litchi_convert::Converted<Vec<u8>>) {
    assert!(converted.report.findings().iter().any(|finding| {
        finding.category == Category::Cells
            && matches!(
                finding.reason,
                Reason::ExceedsTargetLimit {
                    limit: TargetLimit::Columns,
                    ..
                }
            )
    }));
}

fn note_count(book: &common::sheet::Book) -> usize {
    book.sheets
        .iter()
        .flat_map(|sheet| sheet.features.iter())
        .filter(|feature| feature.starts_with("note "))
        .count()
}

#[test]
fn wide_column_span_survives_xlsx_xlsb_xls_and_direct_xls_routes() {
    let source = wide_xlsx();
    let strict = convert(
        &source,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .expect("unused source XFs do not create a loss");
    assert!(
        strict.report.is_lossless(),
        "{:?}",
        strict.report.findings()
    );
    let direct = convert(&source, FileFormat::Xls, &Options::new()).expect("XLSX -> XLS");
    assert_xls_reopens(&direct.output);
    assert_column_limit_finding(&direct);

    let intermediate = convert(&source, FileFormat::Xlsb, &Options::new()).expect("XLSX -> XLSB");
    let package = litchi_xlsb::Package::from_bytes(&intermediate.output).expect("XLSB reopens");
    let workbook = package.workbook().expect("XLSB workbook");
    let grid = workbook
        .grid(0)
        .expect("XLSB worksheet grid")
        .expect("worksheet");
    let columns = grid.worksheet().column_infos();
    assert_eq!(columns.len(), 1, "uniform spans use one BrtColInfo record");
    assert_eq!(
        (columns[0].first_column, columns[0].last_column),
        (0, 16_383)
    );
    let via_xls =
        convert(&intermediate.output, FileFormat::Xls, &Options::new()).expect("XLSB -> XLS");
    assert_xls_reopens(&via_xls.output);
    assert_column_limit_finding(&via_xls);
    let xls_package = litchi_xls::Package::from_bytes(&via_xls.output).expect("XLS output reopens");
    let reader = xls_package.reader_ref().expect("XLS reader");
    let worksheet = reader.xls_worksheet(0).expect("first XLS worksheet");
    assert!(matches!(
        worksheet.get_cell(0, 0).expect("A1 cell").value(),
        CellValue::String(value) if value == "kept"
    ));
}

#[test]
fn native_xlsx_xlsb_xls_routes_reopen() {
    let pairs = common::pairs(FileFormat::Xlsx, FileFormat::Xlsb);
    assert!(!pairs.is_empty(), "native XLSX/XLSB fixtures");
    for pair in pairs {
        let source = pair.source_bytes();
        let intermediate = convert(&source, FileFormat::Xlsb, &Options::new())
            .unwrap_or_else(|error| panic!("{} XLSX -> XLSB: {error}", pair.stem));
        let output = convert(&intermediate.output, FileFormat::Xls, &Options::new())
            .unwrap_or_else(|error| panic!("{} XLSB -> XLS: {error}", pair.stem));
        assert_xls_reopens(&output.output);
        let source_notes = note_count(&book(&source, FileFormat::Xlsx));
        if source_notes > 0 {
            assert_eq!(
                note_count(&book(&output.output, FileFormat::Xls)),
                source_notes,
                "{} comments survive XLSX -> XLSB -> XLS",
                pair.stem
            );
        }
    }
}
