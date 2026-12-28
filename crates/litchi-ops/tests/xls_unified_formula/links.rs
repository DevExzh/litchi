//! Excel workbook links shared by authored and replayed formulas.

use super::property;

use litchi_ops::{Code, File, Key, open_bytes, props};
use litchi_xls::writer::book::{self, Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};

fn set(file: &File, formula: &str) -> litchi_ops::Result<File> {
    file.set("/Sum/A1", props! {Key::wire("FoRmUlA")=>formula})
}

fn cell(row: u32, column: u32, number: f64, formula: Option<&str>) -> Cell {
    Cell {
        row,
        column,
        xf: 0,
        value: Value::Number(number),
        formula: formula.map(|s| Box::new(Formula::parse(s).unwrap())),
    }
}

fn fixture(formula: Option<&str>, cache: f64) -> File {
    let mut data = Sheet::new("Data");
    for i in 0..3 {
        let n = f64::from(i + 1);
        data.cells.push(cell(i, 0, n, None));
        data.cells.push(cell(i, 1, n * 10.0, None));
    }
    let mut sum = Sheet::new("Sum");
    sum.cells.push(cell(0, 0, cache, formula));
    let name = |name: &str, expr: &str, hidden| DefinedName {
        name: name.into(),
        scope: NameScope::Workbook,
        builtin: None,
        function: false,
        hidden,
        formula: Some(litchi_sheet::formula::text::parse(expr).unwrap()),
    };
    let book = Book {
        sheets: vec![sum, data, Sheet::new("O'Brien")],
        names: vec![
            name("Rate", "5", false),
            name("Chain", "Rate+1", false),
            name("SecretTax", "8", true),
        ],
        ..Book::default()
    };
    let written = book::write(&book).unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    open_bytes(written.package.to_bytes().unwrap()).unwrap()
}

#[test]
fn renamed_functions_enforce_their_own_arity() {
    let source = fixture(None, 0.0);
    for formula in [
        "CHISQ.TEST(A1)",
        "T.TEST(1,2,3)",
        "NORM.DIST(1,2,3,4,5)",
        "ODDLYIELD(1,2,3,4,5,6,7,8,9)",
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert!(error.message().contains(formula.split('(').next().unwrap()));
    }
}

#[test]
fn spills_are_not_reduced_to_one_cell() {
    let source = fixture(None, 0.0);
    for formula in [
        "SEQUENCE(3)",
        "FILTER(B1:B3,A1:A3>1)",
        "UNIQUE(A1:A3)",
        "XLOOKUP(1,A1:A3,B1:C3)",
        "IFERROR(XLOOKUP(2,A1:A3,B1:C3),0)",
        "SORT(A1:A3)+1",
        "TEXTSPLIT(A1,\",\")",
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(
            error.code(),
            Code::UnsupportedProperty,
            "{formula}: {error}"
        );
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert!(error.message().contains(if formula.starts_with("IFERROR") {
            "XLOOKUP"
        } else {
            formula.split('(').next().unwrap()
        }));
    }
    assert!(set(&source, "XLOOKUP(1,A1:A3,B1:B3)").is_ok());
}

#[test]
fn sheet_operands_are_reusable_and_refusals_identify_the_reference() {
    let source = fixture(None, 0.0);
    let updated = set(&source, "SUMIFS(Data!B1:B3,Data!A1:A3,2)").unwrap();
    let bytes = updated.to_bytes().unwrap();
    let display = property(&updated, "/Sum/A1", "formula").unwrap();
    assert!(display.contains("Data") && display.contains("B1:B3"));
    assert_eq!(set(&updated, &display).unwrap().to_bytes().unwrap(), bytes);
    let updated = set(&updated, "IFERROR(EOMONTH('O''Brien'!A1,0),Data!B2)").unwrap();
    assert!(
        property(&updated, "/Sum/A1", "formula")
            .unwrap()
            .contains("O''Brien")
    );
    for (formula, reason) in [
        ("IFERROR(Third!A1,1)", "Third"),
        ("[1]Data!A1", "[1]"),
        ("Table1[a]", "Table1[a]"),
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert!(error.message().contains(reason), "{error}");
    }
}

#[test]
fn qualified_workbook_name_falls_back_only_on_existing_tabs() {
    let source = fixture(None, 0.0);
    let written = set(&source, "Data!Rate+1").unwrap();
    assert_eq!(
        property(&written, "/Sum/A1", "formula").as_deref(),
        Some("Rate+1")
    );
    assert!(set(&source, "Missing!Rate+1").is_err());
}
