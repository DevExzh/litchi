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

#[test]
fn deep_scalar_formulas_bypass_the_recursive_conversion_tree() {
    use litchi_core::sheet::{Cell as _, CellValue};

    let bytes = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    let chain = format!("{}1", "1+".repeat(4000));
    let added = format!(
        r#"<x:c r="B1"><x:f>{chain}</x:f></x:c><x:c r="C1"><x:f>{chain}</x:f><x:v>4001</x:v></x:c></x:row>"#
    );
    let updated = xml.replace("</x:row>", &added);
    package
        .replace_part_payloads(vec![(uri, updated.into_bytes())])
        .unwrap();
    let mut input = Vec::new();
    package.write_to(&mut input).unwrap();
    let binary = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    let output = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
    let workbook = output.workbook().unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    for col in [1, 2] {
        let cell = sheet.get_cell(0, col).unwrap();
        let CellValue::Formula { formula, .. } = cell.value() else {
            panic!("lost formula");
        };
        assert_eq!(formula.matches('+').count(), 4000);
    }
}
