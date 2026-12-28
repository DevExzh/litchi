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
