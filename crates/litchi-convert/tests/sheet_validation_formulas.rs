//! Validations calculate in XLS as they do in XLSX.
#![cfg(feature = "sheet")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_xlsx::authoring::{self as x, CompareOp, DvKind};

/// `SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120`: one value of A1:A5 at a time.
const CUSTOM: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 2, 0, 0x0d, 0x19, 0x02, 13, 0, // A1:A5>2
    0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 3, 0, // B1:B5
    0x22, 2, 1, 0, 0x42, 1, 4, 0, 0x1e, 120, 0, 0x0b,
];
/// `MATCH(3,$A$1:$A$5*1,0)`
const BOUND: &[u8] = &[
    0x1e, 3, 0, 0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x1e, 0, 0, 0x42, 3, 64, 0,
];
/// `IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)`: a reference in the end.
const LIST: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x42, 1, 4, 0, 0x1e, 3, 0, 0x0d, 0x19, 0x02,
    13, 0, 0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 16, 0, // B1:B5
    0x25, 0, 0, 4, 0, 0, 0, 0, 0, 0x19, 0x08, 3, 0, 0x22, 3, 1, 0,
];

#[test]
fn a_validation_converted_to_xls_calculates_like_a_cell() {
    let parse = |formula| litchi_sheet::formula::text::parse(formula).unwrap();
    let custom = "SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120";
    let bound = "MATCH(3,$A$1:$A$5*1,0)";
    let list = "IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)";
    for (kind, formula, second, tokens) in [
        (DvKind::Custom, custom, None, CUSTOM),
        (DvKind::List, list, None, LIST),
        (DvKind::Whole, bound, Some(bound), BOUND),
        (DvKind::Decimal, bound, Some(bound), BOUND),
        (DvKind::Date, bound, Some(bound), BOUND),
        (DvKind::Time, bound, Some(bound), BOUND),
        (DvKind::TextLength, bound, Some(bound), BOUND),
    ] {
        let mut sheet = x::Sheet::new("Data");
        sheet.validations.push(x::Validation {
            ranges: vec![x::Range {
                first_row: 0,
                first_column: 3,
                last_row: 0,
                last_column: 3,
            }],
            kind,
            operator: CompareOp::Between,
            formula1: Some(parse(formula)),
            formula2: second.map(parse),
            ..x::Validation::default()
        });
        let mut book = x::Workbook::default();
        book.sheets.push(sheet);
        let source = x::write(&book, &x::Options::default()).unwrap();
        let xls = convert(&source, FileFormat::Xls, &Options::new())
            .unwrap()
            .output;
        let found = xls
            .windows(tokens.len())
            .filter(|window| *window == tokens)
            .count();
        assert_eq!(found, 1 + usize::from(second.is_some()), "{kind:?}");
    }
}
