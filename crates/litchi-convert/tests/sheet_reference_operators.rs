//! Reference operations must survive the binary formula compiler.

#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, convert};
use litchi_sheet::formula::text;
use litchi_xlsx::authoring as x;

#[test]
fn reference_operators_keep_their_arguments_and_cached_results() {
    let formulas = [
        "SUM((A1,B1),C1)",
        "SUM(A1:B2 B1:C3)",
        "SUM((A1:B3 B2:C3,A1))",
    ];
    let mut book = x::Workbook::default();
    let mut sheet = x::Sheet::new("Data");
    for (row, formula) in formulas.iter().enumerate() {
        sheet.cells.push(x::Cell {
            row: u32::try_from(row).unwrap(),
            column: 3,
            xf: 0,
            value: x::Value::Number(42.0),
            formula: Some(Box::new(x::Formula {
                expr: text::parse(formula).unwrap(),
                kind: x::FormulaKind::Normal,
            })),
        });
    }
    book.sheets.push(sheet);
    let input = x::write(&book, &x::Options::default()).unwrap();
    let binary = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(
        !binary
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Formulas)
    );
    let xml = convert(&binary.output, FileFormat::Xlsx, &Options::new()).unwrap();
    let document = litchi_xlsx::Package::from_bytes(&xml.output).unwrap();
    let sheet = document.workbook().sheet(0usize).unwrap().unwrap();
    for (address, expected) in ["D1", "D2", "D3"].into_iter().zip(formulas) {
        let litchi_xlsx::Cell::Formula(formula) = sheet.cell(address).unwrap().stored().unwrap()
        else {
            panic!("missing formula at {address}");
        };
        assert_eq!(formula.text(), expected);
        assert!(
            matches!(formula.cached().unwrap().value(), litchi_xlsx::Value::Number(n) if n.as_str() == "42")
        );
    }
}
