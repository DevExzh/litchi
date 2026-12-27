use super::{Kind, encode_any_length, same_sheet, same_sheet::SameSheet};
use litchi_sheet::formula::text;

/// The classes of the tokens in their order: `R`, `V` or `A` for a reference,
/// an array constant or a function.
fn classes(formula: &str, kind: Kind) -> String {
    let expr = text::parse(formula).unwrap();
    let rgce = encode_any_length(&expr, kind, &mut SameSheet).unwrap().rgce;
    let mut out = String::new();
    let mut at = 0;
    while let Some(&token) = rgce.get(at) {
        at += match token & 0x1f {
            _ if token < 0x20 => match token {
                0x17 => 3 + usize::from(rgce[at + 1]),
                0x19 if rgce[at + 1] & 0x04 != 0 => 6 + 2 * usize::from(rgce[at + 2]),
                0x19 => 4,
                0x1c | 0x1d => 2,
                0x1e => 3,
                0x1f => 9,
                _ => 1,
            },
            0x00 => 8,
            0x01 => 3,
            0x02 => 4,
            0x04 | 0x0c => 5,
            0x05 | 0x0d => 9,
            other => panic!("token {other:#x} of {formula}"),
        };
        if token >= 0x20 {
            out.push(['?', 'R', 'V', 'A'][usize::from(token >> 5)]);
        }
    }
    out
}

fn check(kind: Kind, cases: &[(&str, &str)]) {
    for (formula, expected) in cases {
        assert_eq!(classes(formula, kind), *expected, "{formula}");
    }
}

/// What Excel writes when it saves the formula of a cell as XLS.
#[test]
fn cell_formulas_have_the_classes_of_excel() {
    check(
        Kind::Cell(None),
        &[
            ("A1:A5", "V"),
            ("SUM(A1:A5)", "RV"),
            ("LOOKUP(2,1/(A1:A5<4),B1:B5)", "ARV"),
            ("LOOKUP(2,ABS(A1:A5),B1:B5)", "AARV"),
            ("LOOKUP(2,A1:A5,A1:A5*1)", "RAV"),
            ("LOOKUP(9E9,--LEFT(\"12ab\",ROW(A1:A5)))", "RAAV"),
            ("MATCH(TRUE,INDEX(A1:A5>2,0),0)", "ARV"),
            (
                "INDEX(B1:B5,MATCH(1,INDEX((A1:A5=2)*A1:A5*1,0),0))",
                "RAARVV",
            ),
            ("MAX(INDEX((A1:A5<4)*B1:B5,0))", "AARV"),
            ("INDEX(IF(A1:A5>1,A1:A5),2)", "VRRV"),
            ("INDEX(A1:A5,A1:A5*1)", "RVV"),
            ("TREND(A1:A5*1,B1:B5)", "ARV"),
            ("GROWTH(ABS(A1:A5),B1:B5)", "AARV"),
            ("LINEST(A1:A5*1,B1:B5)", "ARV"),
            ("LOGEST(A1:A5*1,B1:B5)", "ARV"),
            ("FREQUENCY(A1:A5,A1:A5*1)", "RAV"),
            ("IRR(A1:A5*1)", "AV"),
            ("MIRR(A1:A5*1,0.1,0.1)", "AV"),
            ("ROWS(A1:A5*1)", "AV"),
            ("MODE(A1:A5*1)", "AV"),
            ("SUM(ABS(A1:A5))", "VVV"),
            ("SUMPRODUCT(A1:A5*1,B1:B5)", "AAV"),
            (
                "SUMPRODUCT(--ISNUMBER(MATCH(ABS(A1:A5),A1:A5,0)))",
                "AARAAV",
            ),
            ("SUMPRODUCT(IF(A1:A5>1,A1:A5))", "VRAV"),
            ("SUMPRODUCT(MAX((A1:A5<4)*B1:B5))", "AAAV"),
            ("SUMPRODUCT(MAX(ABS(A1:A5*1)))", "VAAV"),
            ("SUMPRODUCT(MAX(OFFSET(A1:A5,A1:A5*1,1,1)))", "RARAV"),
            ("SUMPRODUCT(VLOOKUP(A1:A5,A1:A5,A1:A5,1))", "VRRAV"),
            ("SUMPRODUCT(INDIRECT(A1:A5,1))", "AAV"),
            ("INDEX(OFFSET(A1:A5,A1:A5*1,1,1),1)", "RVRV"),
            ("SUM(TRANSPOSE(A1:A5))", "VAV"),
            ("TRANSPOSE(A1:A2)", "VV"),
            ("SUM({1;2;3;4;5})", "AV"),
            ("ABS({1;2;3})", "VV"),
            ("SUM(SUMIF(A1:A5,{1;2;3;4;5},B1:B5))", "RARVV"),
            ("IF({TRUE,FALSE},1,2)", "AV"),
            ("VLOOKUP({1;2;3},A1:A5,A1:A5,1)", "VRRV"),
            ("DSUM(A1:A5,{1;2;3},A1:A5)", "RVRV"),
            ("GETPIVOTDATA(A1,A2,B1,B2)", "RRVVV"),
            ("MATCH(1,A1:A5,{1;2;3})", "RVV"),
            ("SUM(IF(A1:A5>2,B1:B5))", "VRRV"),
            ("CHOOSE(1,ABS(A1:A5),2)", "VVV"),
        ],
    );
}

/// The same for formulas entered as array formulas.
#[test]
fn array_formulas_have_the_classes_of_excel() {
    check(
        Kind::Array,
        &[
            ("SUM(IF(A1:A5>2,B1:B5))", "ARRV"),
            ("MAX(IF(A1:A5<4,A1:A5*B1:B5,0))", "AAARV"),
            ("SUM(ABS(A1:A5))", "AAV"),
            ("SUM(OFFSET(A1:A5,A1:A5*1,1,1))", "RVRV"),
            ("ISNA(A1:A5*1)", "VV"),
            ("TRANSPOSE(A1:A5*1)", "AV"),
            ("TYPE(A1:A5*1)", "AV"),
            ("CHOOSE(ABS(A1:A5),A1:A5)", "AARV"),
            ("MATCH(1,A1:A5,ABS(A1:A5))", "RVVV"),
            ("DSUM(A1:A5,A1:A5*1,A1:A5)", "RVRV"),
        ],
    );
}

/// The same for the formulas of conditional formats.
#[test]
fn rules_have_the_classes_of_excel() {
    check(
        Kind::Format(None),
        &[
            ("SUM(IF(A1:A5>2,B1:B5))>0", "ARRV"),
            ("AND(A1:A5>0)", "AV"),
            ("SUM(ABS(A1:A5))>1", "AAV"),
            ("IF(A1=1,B1,B2)", "ARRV"),
            ("ABS(A1)>0", "VV"),
            ("LOOKUP(2,1/(A1:A5<4),B1:B5)=30", "ARV"),
        ],
    );
}

/// The same for validations. Excel calculates them as cells do.
#[test]
fn validations_have_the_classes_of_excel() {
    check(
        Kind::Validation(None),
        &[
            ("SUM(IF(A1:A5>2,B1:B5))=120", "VRRV"),
            ("MATCH(3,A1:A5*1,0)=3", "VV"),
            ("OR(A1:A5=4)", "VV"),
            ("LOOKUP(2,1/(A1:A5<4),B1:B5)=30", "ARV"),
        ],
    );
    check(
        Kind::ListSource(None),
        &[
            ("A1:A5", "R"),
            ("IF(SUM(A1:A5*1)>3,B1:B5,A1:A5)", "VVRRR"),
            ("INDIRECT(\"B\"&MAX(A1:A5*1)&\":B5\")", "VVR"),
            ("A1:INDEX(A1:A5,MATCH(3,A1:A5*1,0))", "RRVVR"),
        ],
    );
}

#[test]
fn a_rule_may_nest_as_deep_as_excel_opens() {
    let nested = |levels| format!("{}A1{}>0", "ABS(".repeat(levels), ")".repeat(levels));
    for (levels, fits) in [(9, true), (64, true), (65, false)] {
        let compiled = same_sheet::compile_rule(&nested(levels), Kind::Format(None));
        assert_eq!(compiled.is_ok(), fits, "{levels} levels");
    }
    // Excel opens fewer levels of the functions that jump.
    let nested = |start: &str, end: &str, levels| {
        format!("{}A1{}", start.repeat(levels), end.repeat(levels))
    };
    for (start, end) in [("IF(A1=1,", ",0)"), ("CHOOSE(1,", ",0)")] {
        for (levels, fits) in [(38, true), (39, false)] {
            let formula = nested(start, end, levels);
            let compiled = same_sheet::compile_rule(&formula, Kind::Format(None));
            assert_eq!(compiled.is_ok(), fits, "{levels} levels of {start}");
        }
    }
}

/// The bytes Excel writes, with the jumps past the choices not taken.
#[test]
fn choose_has_the_jumps_of_excel() {
    let expr = text::parse("CHOOSE(1,{1;2;3;4;5},2)").unwrap();
    let encoded = encode_any_length(&expr, Kind::Name, &mut SameSheet).unwrap();
    assert_eq!(
        encoded.rgce,
        [
            0x1e, 1, 0, // the index
            0x19, 0x04, 2, 0, 6, 0, 18, 0, 25, 0, // two choices and the function
            0x60, 0, 0, 0, 0, 0, 0, 0, 0x19, 0x08, 10, 0, // the array
            0x1e, 2, 0, 0x19, 0x08, 3, 0, // the number
            0x22, 3, 100, 0,
        ]
    );
}
