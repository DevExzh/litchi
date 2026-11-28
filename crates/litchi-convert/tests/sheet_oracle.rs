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
        // Data bars, colour scales and icon sets are reported, not
        // converted.
        (
            "excel-conditional-drawings",
            FileFormat::Xls | FileFormat::Xlsx,
            FileFormat::Xls | FileFormat::Xlsx,
        ) => &[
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
        ("excel-values-formulas-chart", FileFormat::Xlsb, FileFormat::Xls) => {
            &["Sheet2!B4: formula"]
        },
        // The XLSB reader renders no external references.
        ("excel-links-objects", FileFormat::Xlsb, _) => {
            &["Sheet1!B2: formula", "Sheet1!B3: formula"]
        },
        _ => &[],
    }
}

/// Dumps the differences of every native pair without failing; run with
/// `--ignored --nocapture` to survey them.
#[test]
#[ignore = "survey helper"]
fn survey_native_twins() {
    for (from, to) in [
        (FileFormat::Xls, FileFormat::Xlsx),
        (FileFormat::Xlsx, FileFormat::Xlsb),
    ] {
        for pair in common::pairs(from, to) {
            let left = book(&pair.source_bytes(), from);
            let right = book(&pair.twin_bytes(), to);
            let differences = left.differences(&right);
            println!("== {} {from:?} vs {to:?}: {}", pair.stem, differences.len());
            for line in differences.iter().take(20) {
                println!("  {line}");
            }
        }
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
