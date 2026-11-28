//! ODS through the generic workbook path: `File::workbook` lends ODS
//! worksheets through the sheet traits, and every cell they read agrees with
//! the node view's `File::get` and `File::query` reads of the same file.

#![cfg(feature = "ods")]
#![allow(clippy::expect_used, clippy::unwrap_used, reason = "test assertions")]

use std::path::PathBuf;

use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait, Worksheet as _};
use litchi_ops::{Code, ElementKind, File, NewNode, keys};

const FIXTURES: [&str; 5] = [
    "odf/corpus/calc-two-sheets.ods",
    "odf/corpus/calc-formulas.ods",
    "odf/corpus/calc-cell-styles.ods",
    "odf/corpus/calc-unicode-chinese.ods",
    "odf/ods/grid-padding-package.ods",
];

fn fixture(relative: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

/// The file on both open routes.
fn routes(relative: &str) -> [File; 2] {
    let path = fixture(relative);
    [
        litchi_ops::open(&path).expect("open"),
        litchi_ops::open_bytes(std::fs::read(&path).expect("read")).expect("open bytes"),
    ]
}

fn format_prop(file: &File, path: &str, key: &str) -> Option<serde_json::Value> {
    let json = serde_json::to_value(file.get(path).expect("path").view()).unwrap();
    json["format"].get(key).cloned()
}

/// Check one stored value against the node at `path`.
fn agree(file: &File, path: &str, value: &CellValue) {
    let text = file
        .get(path)
        .expect("path")
        .view()
        .text()
        .unwrap()
        .map(std::borrow::Cow::into_owned)
        .unwrap_or_default();
    match value {
        CellValue::String(string) => assert_eq!(string, &text, "{path}"),
        CellValue::Float(number) => {
            let kind = format_prop(file, path, "type").expect("a typed number");
            assert!(
                ["Number", "Currency", "Percentage"].contains(&kind.as_str().unwrap()),
                "{path}: {kind}"
            );
            if kind == "Number" {
                assert_eq!(text.parse::<f64>().ok(), Some(*number), "{path}");
            }
        },
        CellValue::Bool(_) => {
            assert_eq!(
                format_prop(file, path, "type"),
                Some("Boolean".into()),
                "{path}"
            );
        },
        CellValue::DateTime(_) => {
            let kind = format_prop(file, path, "type").expect("a typed date");
            assert!(kind == "Date" || kind == "Time", "{path}: {kind}");
        },
        CellValue::Formula {
            formula,
            cached_value,
            ..
        } => {
            let stored = format_prop(file, path, "formula").expect("a formula");
            assert!(
                stored.as_str().unwrap().ends_with(formula.as_str()),
                "{path}: {stored} / {formula}"
            );
            if let Some(cached) = cached_value {
                agree_cached(file, path, cached);
            }
        },
        CellValue::Empty => assert!(text.is_empty(), "{path}"),
        other => panic!("{path}: unexpected value {other:?}"),
    }
}

fn agree_cached(file: &File, path: &str, cached: &CellValue) {
    if let CellValue::Float(number) = cached {
        let shown = format_prop(file, path, "cachedValue").expect("a cached value");
        assert_eq!(
            shown.as_str().unwrap().parse::<f64>().ok(),
            Some(*number),
            "{path}"
        );
    }
}

#[test]
fn every_worksheet_cell_agrees_with_the_node_view() {
    for relative in FIXTURES {
        for file in routes(relative) {
            let workbook = file.workbook().expect("an ODS workbook view");
            let names = workbook.worksheet_names().unwrap();
            assert_eq!(WorkbookTrait::worksheet_names(&workbook), names.as_slice());
            assert_eq!(WorkbookTrait::worksheets(&workbook).count(), names.len());

            // The content cells of the node view, as `/sheet[N]/A1` paths.
            let mut expected: Vec<String> = file
                .query("cell")
                .unwrap()
                .map(|node| node.unwrap().path().to_string())
                .collect();
            let mut seen = Vec::new();
            for (index, name) in names.iter().enumerate() {
                let sheet = WorkbookTrait::worksheet_by_index(&workbook, index).unwrap();
                assert_eq!(sheet.name(), name);
                let mut rows = 0;
                for cell in sheet.cells() {
                    let cell = cell.unwrap();
                    let path = format!("/sheet[{}]/{}", index + 1, cell.coordinate());
                    agree(&file, &path, cell.value());
                    assert_eq!(
                        sheet.cell(cell.row(), cell.column()).unwrap().value(),
                        cell.value()
                    );
                    assert_eq!(
                        sheet
                            .cell_value(cell.row(), cell.column())
                            .unwrap()
                            .as_ref(),
                        cell.value()
                    );
                    assert_eq!(
                        sheet
                            .cell_by_coordinate(&cell.coordinate())
                            .unwrap()
                            .value(),
                        cell.value()
                    );
                    let row = sheet.row(cell.row() as usize - 1).unwrap();
                    assert_eq!(&row[cell.column() as usize - 1], cell.value());
                    rows = rows.max(cell.row() as usize);
                    seen.push(path);
                }
                assert_eq!(sheet.row_count(), rows, "{relative} {name}");
                assert_eq!(sheet.rows().count(), rows, "{relative} {name}");
                if let Some((first_row, first_column, last_row, last_column)) = sheet.dimensions() {
                    assert!(first_row <= last_row && first_column <= last_column);
                    assert_eq!(last_row as usize, rows);
                    assert_eq!(last_column as usize, sheet.column_count());
                }
            }
            expected.sort();
            seen.sort();
            assert_eq!(seen, expected, "{relative}");
        }
    }
}

#[test]
fn formulas_carry_their_expression_and_cached_value() {
    let [file, _] = routes("odf/corpus/calc-formulas.ods");
    let workbook = file.workbook().unwrap();
    let sheet = WorkbookTrait::worksheet_by_name(&workbook, "Sheet1").unwrap();
    let cell = sheet.cell_by_coordinate("A4").unwrap();
    assert!(cell.is_formula());
    assert_eq!(
        cell.value(),
        &CellValue::Formula {
            formula: "SUM([.A1:.A2])".to_owned(),
            cached_value: Some(Box::new(CellValue::Float(7.0))),
            is_array: false,
            array_range: None,
        }
    );
}

#[test]
fn padding_runs_are_not_cells_and_coordinates_are_checked() {
    let [file, _] = routes("odf/ods/grid-padding-package.ods");
    let workbook = file.workbook().unwrap();
    let sheet = WorkbookTrait::worksheet_by_index(&workbook, 0).unwrap();
    // The extent ends at the last content cell, far inside the padded grid.
    assert!(sheet.row_count() < 1_000, "{}", sheet.row_count());
    assert!(sheet.column_count() < 1_000, "{}", sheet.column_count());
    assert_eq!(sheet.cell(1_000_000, 1).unwrap().value(), &CellValue::Empty);
    assert_eq!(sheet.cell(0, 1).unwrap_err().code(), Code::OutOfRange);
    assert_eq!(
        sheet.cell_by_coordinate("1A").unwrap_err().code(),
        Code::InvalidArgument
    );
    assert!(sheet.row(sheet.row_count()).is_err());
    assert_eq!(
        WorkbookTrait::worksheet_by_index(&workbook, 99)
            .map(drop)
            .unwrap_err()
            .code(),
        Code::NotFound
    );
}

/// A cell annotation is the cell's note, not its text: neither the node
/// view nor the worksheet reads the annotation's author or paragraphs as
/// cell text, on either open route.
#[test]
fn annotations_do_not_leak_into_cell_text() {
    let [file, _] = routes("odf/corpus/calc-two-sheets.ods");
    let noted = file
        .add(
            "/sheet1/C3",
            NewNode::new(ElementKind::Comment)
                .prop(keys::comment::TEXT, "NOTE")
                .prop(keys::comment::AUTHOR, "me"),
        )
        .unwrap()
        .into_file();
    let bytes = noted.to_bytes().unwrap();
    let temporary = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(temporary.path(), &bytes).unwrap();
    for file in [
        litchi_ops::open_bytes(bytes.clone()).unwrap(),
        litchi_ops::open(temporary.path()).unwrap(),
    ] {
        let text = file
            .get("/sheet1/C3")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .map(std::borrow::Cow::into_owned);
        assert_eq!(text.as_deref(), Some("another"));
        let workbook = file.workbook().unwrap();
        let sheet = WorkbookTrait::worksheet_by_index(&workbook, 0).unwrap();
        assert_eq!(
            sheet.cell_by_coordinate("C3").unwrap().value(),
            &CellValue::String("another".to_owned())
        );
        assert_eq!(file.query("comment").unwrap().count(), 1);
    }
}
