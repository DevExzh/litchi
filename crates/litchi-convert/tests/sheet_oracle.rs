//! Oracle tests of the sheet converters: each native fixture is converted
//! and the result's [`Book`](common::sheet::Book) is compared with the twin
//! Microsoft Excel saved natively in the target format.

#![cfg(feature = "sheet")]

mod common;

use common::sheet::{Book, book};
use litchi_convert::{FileFormat, Options, convert};

/// Differences between a converted workbook and its native twin that are
/// expected, per fixture stem and direction, as substrings of the
/// difference lines.
fn expected(stem: &str, from: FileFormat, to: FileFormat) -> &'static [&'static str] {
    match (stem, from, to) {
        // The BIFF8 target writer supports only classic comparison rules.
        ("excel-conditional-drawings", FileFormat::Xlsx, FileFormat::Xls) => &[
            "cf B3:B8 other",
            "cf C3:C8 other",
            "cf D3:D8 other",
            "cf H3:H8 other",
        ],
        // LET has no BIFF8 form: Excel itself writes an error constant;
        // the converter keeps the cached value and reports the formula.
        ("excel-formula-owners", FileFormat::Xlsx, FileFormat::Xls) => &["Sheet2!F4: formula"],
        // Structured table references need the table model (reported).
        ("excel-values-formulas-chart", FileFormat::Xlsx, FileFormat::Xls) => {
            &["Sheet2!B4: formula"]
        },
        // XLSB targets: the builder writes array formulas without cached
        // results (reported), compiles no union or external references
        // (reported), and its reader renders whole-line names as `#REF!`.
        ("excel-formula-owners", _, FileFormat::Xlsb) => &["Sheet1!C4: value"],
        ("excel-interaction-print", _, FileFormat::Xlsb) => &["name (\"PrintTitles\""],
        ("excel-date1904-breaks", _, FileFormat::Xlsb) => &["name (\"Z_1340DBFB"],
        ("excel-links-objects", _, FileFormat::Xlsb) => {
            &["Sheet1!B2: formula", "Sheet1!B3: formula"]
        },
        ("excel-values-formulas-chart", _, FileFormat::Xlsb) => &["Sheet2!B4: formula"],
        // Both exports omit Table1 and retain the result of SUM(Table1[Quantity]).
        ("excel-values-formulas-chart", FileFormat::Xlsb, FileFormat::Xls | FileFormat::Xlsx) => {
            &["Sheet2!B4: formula"]
        },
        // The XLSB reader renders no external references.
        ("excel-links-objects", FileFormat::Xlsb, _) => {
            &["Sheet1!B2: formula", "Sheet1!B3: formula"]
        },
        _ => &[],
    }
}

fn check_direction(from: FileFormat, to: FileFormat) {
    let pairs = common::pairs(from, to);
    assert!(!pairs.is_empty(), "{from:?} -> {to:?} has native twins");
    let mut failures = Vec::new();
    for pair in pairs {
        let converted = match convert(&pair.source_bytes(), to, &Options::new()) {
            Ok(converted) => converted,
            Err(error) => {
                failures.push(format!("{}: conversion failed: {error}", pair.stem));
                continue;
            },
        };
        let source = book(&pair.source_bytes(), from);
        let output = book(&converted.output, to);
        let twin = book(&pair.twin_bytes(), to);
        // What the native twins themselves disagree on is no converter
        // defect: compare only where source and twin agree.
        let native: Vec<String> = source.differences(&twin);
        let lines: Vec<String> = output
            .differences(&twin)
            .into_iter()
            .filter(|line| !native.contains(line))
            .filter(|line| {
                !expected(&pair.stem, from, to)
                    .iter()
                    .any(|pattern| line.contains(pattern))
            })
            .collect();
        if !lines.is_empty() {
            failures.push(format!(
                "{} {from:?}->{to:?}: {} difference(s)\n  {}",
                pair.stem,
                lines.len(),
                lines
                    .iter()
                    .take(15)
                    .cloned()
                    .collect::<Vec<_>>()
                    .join("\n  ")
            ));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn xls_to_xlsx_matches_native_twins() {
    check_direction(FileFormat::Xls, FileFormat::Xlsx);
}

#[allow(dead_code, reason = "used as directions land")]
fn unused(_: Book) {}

#[test]
fn xlsx_to_xls_matches_native_twins() {
    check_direction(FileFormat::Xlsx, FileFormat::Xls);
}

#[test]
fn xlsx_to_xls_publishes_the_same_bounded_bytes_from_both_sources() {
    let bytes = common::pairs(FileFormat::Xlsx, FileFormat::Xls)[0].source_bytes();
    let book = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    let opened = |options: &Options| {
        litchi_convert::opened::Package::Xlsx(&book).convert(FileFormat::Xls, options)
    };
    let expected = convert(&bytes, FileFormat::Xls, &Options::new())
        .unwrap()
        .output;
    for limit in [expected.len(), expected.len() - 1] {
        let options =
            Options::new().limits(litchi_convert::Limits::new().max_output_bytes(limit as u64));
        let from_bytes = convert(&bytes, FileFormat::Xls, &options);
        let from_handle = opened(&options);
        if limit == expected.len() {
            assert_eq!(from_bytes.unwrap().output, expected);
            assert_eq!(from_handle.unwrap().output, expected);
        } else {
            assert!(matches!(
                from_bytes,
                Err(litchi_convert::Error::LimitExceeded { .. })
            ));
            assert!(matches!(
                from_handle,
                Err(litchi_convert::Error::LimitExceeded { .. })
            ));
        }
    }
}

#[test]
fn xls_to_xlsb_matches_native_twins() {
    check_direction(FileFormat::Xls, FileFormat::Xlsb);
}

#[test]
fn xlsb_to_xls_matches_native_twins() {
    check_direction(FileFormat::Xlsb, FileFormat::Xls);
}

#[test]
fn xlsx_to_xlsb_matches_native_twins() {
    check_direction(FileFormat::Xlsx, FileFormat::Xlsb);
}

#[test]
fn xlsb_to_xlsx_matches_native_twins() {
    check_direction(FileFormat::Xlsb, FileFormat::Xlsx);
}

#[test]
fn excel_let_parameter_is_inline_in_the_xlsx_twin() {
    use litchi_convert::{Category, Location, Reason};
    use litchi_xlsx::Cell;

    let root = common::corpus_root().join("excel");
    let source = litchi_xlsb::Package::open(root.join("excel-formula-owners.xlsb")).unwrap();
    let names = source.workbook().unwrap().defined_name_entries().unwrap();
    assert!(
        names
            .iter()
            .any(|n| n.name == "_xlpm.x" && n.formula_binding)
    );

    let twin = litchi_xlsx::Package::open(root.join("excel-formula-owners.xlsx")).unwrap();
    assert!(
        !twin
            .workbook_ref()
            .defined_names()
            .iter()
            .any(|n| n.name == "_xlpm.x")
    );
    let sheet = twin.workbook_ref().sheet("Sheet2").unwrap().unwrap();
    let Some(Cell::Formula(formula)) = sheet.cell("F4").unwrap().stored() else {
        panic!("expected Excel's LET formula in Sheet2!F4");
    };
    assert_eq!(formula.text(), "_xlfn.LET(_xlpm.x,7,_xlpm.x*_xlpm.x+1)");

    let converted = litchi_convert::sheet::xlsb_to_xlsx(&source, &Options::new()).unwrap();
    let sheet = converted
        .output
        .workbook_ref()
        .sheet("Sheet2")
        .unwrap()
        .unwrap();
    let output = sheet.cell("F4").unwrap().stored();
    if let Some(Cell::Formula(formula)) = output {
        assert!(formula.text().contains("_xlpm.x"));
    } else {
        assert!(
            matches!(output, Some(Cell::Value(litchi_xlsx::Value::Number(n))) if n.as_f64() == Some(50.0))
        );
        let cell = Location::Cell {
            sheet: 1,
            row: 3,
            column: 5,
        };
        assert!(converted.report.findings().iter().any(|f| {
            f.category == Category::Formulas
                && f.location == cell
                && f.reason == Reason::CachedValueOnly
        }));
    }
}
