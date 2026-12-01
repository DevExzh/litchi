//! Round trips (A -> B -> A keeps A's content), output validity, BIFF8
//! limit findings and the `OnLoss::Fail` policy of the sheet converters.

#![cfg(feature = "sheet")]

mod common;

use common::sheet::book;
use litchi_convert::{Category, Error, FileFormat, OnLoss, Options, Reason, TargetLimit, convert};

const FORMATS: [FileFormat; 3] = [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb];

/// Native fixtures of `format` (one per stem).
fn fixtures(format: FileFormat) -> Vec<common::Pair> {
    let twin = if format == FileFormat::Xlsx {
        FileFormat::Xls
    } else {
        FileFormat::Xlsx
    };
    common::pairs(format, twin)
}

/// Differences a round trip through `via` may show, as substrings, with
/// the reason each is expected.
fn expected(from: FileFormat, via: FileFormat) -> Vec<&'static str> {
    let mut patterns = expected_via(via).to_vec();
    patterns.extend_from_slice(expected_from(from));
    patterns
}

fn expected_via(via: FileFormat) -> &'static [&'static str] {
    match via {
        // XLSB: union and external references are not compiled, array
        // formulas lose cached results, whole-line names render as #REF!;
        // every case is reported as a finding.
        FileFormat::Xlsb => &[
            "name (\"PrintTitles\"",
            "name (\"Z_1340DBFB",
            "Sheet1!B2: formula",
            "Sheet1!B3: formula",
            "Sheet1!C4: value",
            "Sheet2!B4: formula",
            "Sheet2!F4",
            "Sheet2!A4: formula",
            "Sheet2!D4: formula",
            "Sheet1!J4: formula",
            "Sheet1!M4: formula",
            // Validations, conditional formats and hyperlinks are reported
            // by the XLSB writer.
            ": dv ",
            ": cf ",
            ": header ",
            ": footer ",
            "break ",
        ],
        // XLS: structured references, LET and dynamic-array functions
        // keep only their cached values (reported).
        FileFormat::Xls => &[
            "Sheet2!B4: formula",
            "Sheet2!F4: formula",
            "Sheet1!J4: formula",
            "Sheet1!M4: formula",
            "_xlpm",
            // Data bars, colour scales, icon sets and other Excel 2007
            // rule types are reported; BIFF8 CF12 expression formulas are
            // not rendered by the XLS reader.
            " other ",
            "expression  only",
        ],
        _ => &[],
    }
}

fn expected_from(from: FileFormat) -> &'static [&'static str] {
    match from {
        // XLS sources: data bars, colour scales, icon sets and CF12
        // expression rules are reported when read.
        FileFormat::Xls => &[" other ", "expression  only"],
        // XLSB sources: the leaf reader renders no external references.
        FileFormat::Xlsb => &[
            "Sheet1!B2: formula",
            "Sheet1!B3: formula",
            "Sheet2!B4: formula",
            "Sheet1!C4: value",
            "name (\"PrintTitles\"",
        ],
        // Data tables keep their cached values only (reported).
        FileFormat::Xlsx => &["Sheet1!J4: formula", "Sheet1!M4: formula"],
        _ => &[],
    }
}

#[test]
fn round_trips_keep_the_source_content() {
    let mut failures = Vec::new();
    for from in FORMATS {
        for via in FORMATS {
            if from == via {
                continue;
            }
            for fixture in fixtures(from) {
                let source = fixture.source_bytes();
                let there = match convert(&source, via, &Options::new()) {
                    Ok(converted) => converted.output,
                    Err(error) => {
                        failures.push(format!("{} {from:?}->{via:?}: {error}", fixture.stem));
                        continue;
                    },
                };
                let back = match convert(&there, from, &Options::new()) {
                    Ok(converted) => converted.output,
                    Err(error) => {
                        failures.push(format!("{} {via:?}->{from:?}: {error}", fixture.stem));
                        continue;
                    },
                };
                let lines: Vec<String> = book(&back, from)
                    .differences(&book(&source, from))
                    .into_iter()
                    .filter(|line| {
                        !expected(from, via)
                            .iter()
                            .any(|pattern| line.contains(pattern))
                    })
                    .collect();
                if !lines.is_empty() {
                    failures.push(format!(
                        "{} {from:?}->{via:?}->{from:?}:\n  {}",
                        fixture.stem,
                        lines
                            .iter()
                            .take(10)
                            .cloned()
                            .collect::<Vec<_>>()
                            .join("\n  ")
                    ));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn outputs_reopen_without_tolerance_warnings() {
    for from in FORMATS {
        for to in FORMATS {
            if from == to {
                continue;
            }
            for fixture in fixtures(from) {
                let output = convert(&fixture.source_bytes(), to, &Options::new())
                    .unwrap_or_else(|error| panic!("{} {from:?}->{to:?}: {error}", fixture.stem))
                    .output;
                match to {
                    FileFormat::Xls => {
                        let package =
                            litchi_xls::Package::from_bytes(&output).expect("XLS reopens");
                        let report = package
                            .workbook()
                            .tolerance_report()
                            .expect("tolerance report");
                        assert!(
                            report.is_clean(),
                            "{} {from:?}->{to:?}: {report:?}",
                            fixture.stem
                        );
                    },
                    FileFormat::Xlsx => {
                        litchi_xlsx::Package::from_bytes(&output).expect("XLSX reopens");
                    },
                    _ => {
                        let package =
                            litchi_xlsb::Package::from_bytes(&output).expect("XLSB reopens");
                        let workbook = package.workbook().expect("XLSB workbook");
                        for tab in workbook.sheets() {
                            if tab.worksheet_position().is_some() {
                                workbook
                                    .grid(tab.position().get())
                                    .expect("XLSB sheet reads");
                            }
                        }
                    },
                }
            }
        }
    }
}

/// An XLSX workbook with content beyond the BIFF8 grid and text limits.
fn oversized_xlsx() -> Vec<u8> {
    let mut edit = litchi_xlsx::Package::new().unwrap().edit().unwrap();
    {
        let mut sheet = edit.sheet(0_usize).unwrap().unwrap();
        sheet.set("A1", "kept").unwrap();
        sheet.set("A70000", "beyond the rows").unwrap();
        sheet.set("IW1", "beyond the columns").unwrap();
    }
    edit.commit().unwrap().into_package().to_bytes().unwrap()
}

#[test]
fn biff8_limits_are_reported() {
    let converted = convert(&oversized_xlsx(), FileFormat::Xls, &Options::new()).unwrap();
    let findings = converted.report.findings();
    assert!(
        findings
            .iter()
            .any(|finding| finding.category == Category::Cells
                && matches!(
                    finding.reason,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Rows,
                        ..
                    }
                ))
    );
    assert!(
        findings
            .iter()
            .any(|finding| finding.category == Category::Cells
                && matches!(
                    finding.reason,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Rows | TargetLimit::Columns,
                        ..
                    }
                ))
    );
    let output = book(&converted.output, FileFormat::Xls);
    let sheet = &output.sheets[0];
    assert_eq!(sheet.cells[&(0, 0)].value, "s:kept");
    assert!(!sheet.cells.contains_key(&(0, 256)));
    assert!(!sheet.cells.contains_key(&(69_999, 0)));
}

#[test]
fn fail_policy_refuses_the_first_loss() {
    let options = Options::new().on_loss(OnLoss::Fail);
    let error = convert(&oversized_xlsx(), FileFormat::Xls, &options).unwrap_err();
    assert!(matches!(error, Error::LossRefused { .. }), "{error}");
    // A lossless conversion still succeeds under the policy.
    let mut edit = litchi_xlsx::Package::new().unwrap().edit().unwrap();
    edit.sheet(0_usize).unwrap().unwrap().set("A1", 42).unwrap();
    let small = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let converted = convert(&small, FileFormat::Xls, &options).unwrap();
    assert!(
        converted.report.is_lossless(),
        "{:?}",
        converted.report.findings()
    );
}

#[test]
fn xml_attribute_budget_is_applied_to_generated_xlsx() {
    let fixture = fixtures(FileFormat::Xls)
        .into_iter()
        .next()
        .expect("an XLS fixture");
    let options = Options::new().limits(litchi_convert::Limits::new().max_xml_attributes(1));
    let error = convert(&fixture.source_bytes(), FileFormat::Xlsx, &options).unwrap_err();
    assert!(matches!(error, Error::Write { .. }), "{error}");
}

#[test]
fn reopen_entry_budget_reaches_each_sheet_reader() {
    let options =
        Options::new().reopen_limits(litchi_convert::ReopenLimits::new().max_entry_bytes(1));
    for (source, target) in [
        (FileFormat::Xls, FileFormat::Xlsx),
        (FileFormat::Xlsx, FileFormat::Xls),
        (FileFormat::Xlsb, FileFormat::Xlsx),
    ] {
        let fixture = fixtures(source)
            .into_iter()
            .next()
            .expect("a sheet fixture");
        let error = convert(&fixture.source_bytes(), target, &options).unwrap_err();
        assert!(
            matches!(error, Error::Read { format, .. } if format == source),
            "{source:?} -> {target:?}: {error}"
        );
    }
}

#[tokio::test]
async fn evaluator_checks_a_formula_after_xlsb_conversion() {
    let source = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx"
    ));
    let converted = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
    let workbook = package.workbook().unwrap();
    let evaluator = litchi_eval::FormulaEvaluator::new(workbook);
    let value = evaluator.evaluate_cell("Sheet2", 4, 2).await.unwrap();
    assert!(
        matches!(value, litchi_core::sheet::CellValue::Float(number) if (number - 14.0).abs() < f64::EPSILON)
    );
}

/// An XLS sheet whose second merged range overlaps its first converts to
/// XLSX with the first kept and the second dropped and reported, as Excel
/// and LibreOffice merge them.
#[test]
fn overlapping_xls_merges_keep_the_first_and_report_the_rest() {
    use litchi_xls::writer::book::{Book, Range, Sheet};
    let range = |first_row, first_column, last_row, last_column| Range {
        first_row,
        first_column,
        last_row,
        last_column,
    };
    let mut sheet = Sheet::new("Merged");
    // B2:B3, then B2:D2 over its first cell, then the disjoint B4:E4.
    sheet.merges = vec![range(1, 1, 2, 1), range(1, 1, 1, 3), range(3, 1, 3, 4)];
    let workbook = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let xls = litchi_xls::writer::book::write(&workbook)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let dropped: Vec<_> = converted
        .report
        .findings()
        .iter()
        .filter(|finding| finding.category == Category::Merges)
        .collect();
    assert_eq!(dropped.len(), 1, "{dropped:?}");
    assert_eq!(dropped[0].reason, Reason::NotRepresentable);
    assert!(matches!(
        dropped[0].location,
        litchi_convert::Location::Range {
            first_row: 1,
            first_column: 1,
            last_row: 1,
            last_column: 3,
            ..
        }
    ));
    let output = book(&converted.output, FileFormat::Xlsx);
    assert_eq!(
        output.sheets[0].merges.iter().copied().collect::<Vec<_>>(),
        [(1, 1, 2, 1), (3, 1, 3, 4)]
    );
}

/// A sheet past the default XML audit of earlier releases (250,000
/// attributes, 1,000,000 events in one part) converts to XLSX and reopens,
/// as the reader accepts it.
#[test]
fn a_large_xls_sheet_converts_to_xlsx_the_reader_accepts() {
    use litchi_xls::writer::book::{Book, Cell, RichText, Sheet, Value};
    let mut sheet = Sheet::new("Large");
    sheet.cells = (0..210_000_u32)
        .map(|index| Cell {
            row: index / 10,
            column: index % 10,
            xf: 0,
            value: Value::Text(RichText::plain(format!("t{}", index % 97))),
            formula: None,
        })
        .collect();
    let workbook = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let xls = litchi_xls::writer::book::write(&workbook)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = book(&converted.output, FileFormat::Xlsx);
    assert_eq!(output.sheets[0].cells.len(), 210_000);
}

/// A user-defined name stored empty, which XLSX cannot hold, converts under
/// a generated name the formulas that refer to it share, and is reported.
#[test]
fn an_empty_xls_defined_name_converts_under_a_generated_name() {
    let xls = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/627436.xls"
    ))
    .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let renamed: Vec<_> = converted
        .report
        .findings()
        .iter()
        .filter(|finding| {
            finding.category == Category::DefinedNames && finding.reason == Reason::Approximated
        })
        .collect();
    assert_eq!(renamed.len(), 1, "{renamed:?}");
    let output = book(&converted.output, FileFormat::Xlsx);
    assert!(
        output
            .names
            .iter()
            .any(|(name, _, _)| name == "_EmptyName1"),
        "{:?}",
        output.names
    );
    assert!(output.names.iter().all(|(name, _, _)| !name.is_empty()));
}
