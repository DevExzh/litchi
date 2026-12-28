//! BIFF8 tokens for functions called through workbook names.
use litchi_sheet::formula::{Function, NameRef, SheetScope, functions, text};
use litchi_xls::formula_expr::{self, EncodeContext, NameToken, Root};

struct Symbols;
impl EncodeContext for Symbols {
    fn name(&mut self, _: &NameRef) -> Option<NameToken> {
        None
    }
    fn ixti(&mut self, _: &SheetScope) -> Option<u16> {
        None
    }
    fn function(&mut self, _: &Function) -> Option<NameToken> {
        Some(NameToken::Name(1))
    }
}
fn tokens(expression: &str) -> Vec<u8> {
    formula_expr::encode(&text::parse(expression).unwrap(), Root::Cell, &mut Symbols)
        .unwrap()
        .rgce
}

#[test]
fn aggregate_keeps_range_expressions_whole() {
    let bytes = tokens("_xlfn.AGGREGATE(14,6,B1:B3/(A1:A3>1),1)");
    assert_eq!(bytes[11], 0x65);
    assert_eq!(bytes[20], 0x65);
    let nested = tokens("AGGREGATE(14,6,ABS(B1:B3)*2,1)");
    assert_eq!(nested[11], 0x65);
    assert_eq!(nested[20], 0x61);
}

#[test]
fn odd_last_yield_accepts_the_optional_basis_only() {
    assert_eq!(functions::biff12_by_name("ODDLYIELD"), Some((461, 7, 8)));
}

#[test]
fn functions_preserve_arrays_and_scalar_arguments() {
    for (formula, classes) in [
        ("MODE.SNGL(A1:A3*1)", &[0x65][..]),
        ("COVARIANCE.P(A1:A3*1,B1:B3*1)", &[0x65, 0x65]),
        ("T.TEST(A1:A3,B1:B3,1,2)", &[0x65, 0x65]),
        ("FORECAST.LINEAR(C1:C3,A1:A3,B1:B3)", &[0x45, 0x65, 0x65]),
        ("XLOOKUP(2,A1:A3*1,B1:B3*1)", &[0x65, 0x65]),
        ("_xlfn._xlws.FILTER(B1:B3,A1:A3>1)", &[0x25, 0x65]),
        ("MAXIFS(A1:A3,B1:B3,C1:C3)", &[0x25, 0x25, 0x45]),
    ] {
        let bytes = tokens(formula);
        let areas: Vec<_> = bytes
            .iter()
            .copied()
            .filter(|byte| matches!(byte, 0x25 | 0x45 | 0x65))
            .collect();
        assert_eq!(areas, classes, "{formula}");
    }
}

#[test]
fn aggregate_consumers_keep_array_and_reference_returns() {
    for (formula, class) in [
        ("SUM(SEQUENCE(3))", 0x62),
        ("SUM(FILTER(B1:B3,A1:A3>1))", 0x62),
        ("SUM(XLOOKUP(2,A1:A3,B1:C3))", 0x22),
        ("SUM(XLOOKUP(2,A1:A3,B1:B3)*2)", 0x62),
    ] {
        let bytes = tokens(formula);
        let call = bytes.windows(4).find(|t| t[2..] == [255, 0]).unwrap();
        assert_eq!(call[0], class, "{formula}");
    }
}
