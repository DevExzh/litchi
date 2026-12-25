//! Cell formulas with functions outside the tokenizer's own short table.

use super::FormulaTokenizer;

#[test]
fn common_functions_compile_and_read_back() {
    for formula in [
        "TEXT(A2,\"0.00\")",
        "COUNTIF(A1:A5,\">0\")",
        "SUMIF(A1:A5,\">0\",B1:B5)",
        "INDEX(A1:B5,MATCH(1,A1:A5,0),2)",
        "IF(AND(A1>0,NOT(ISBLANK(B1))),SUBTOTAL(9,A1:A5),NA())",
        "SUMPRODUCT(A1:A5,B1:B5)",
        "ROUNDUP(MOD(A1,3)/2,1)",
        "TODAY()-DATE(YEAR(NOW()),1,1)",
        "OFFSET($A$1,1,1)",
        "TRIM(UPPER(A1))&PROPER(\"x\")",
    ] {
        let bytes = FormulaTokenizer::new().compile_cell(formula).unwrap();
        let read = crate::formula::render_cell(&bytes, None).unwrap();
        assert_eq!(read.display().trim_start_matches('='), formula);
    }
}

#[test]
fn a_function_reads_values_and_ranges_by_their_class() {
    // Excel's tokens: the range by reference, the criterion as text.
    let bytes = FormulaTokenizer::new()
        .compile_cell("COUNTIF(A1:A5,\">0\")")
        .unwrap();
    assert_eq!(
        bytes,
        [
            0x25, 0, 0, 4, 0, 0, 0xc0, 0, 0xc0, // A1:A5
            0x17, 2, 0, b'>', b'0', // ">0"
            0x41, 0x5a, 1, // COUNTIF
        ]
    );
}

#[test]
fn functions_outside_the_workbook_format_stay_refused() {
    for formula in [
        "SUMIFS(A1:A5,B1:B5,1)",
        "IFERROR(A1,0)",
        "NOSUCH(1)",
        "TEXT(A1)",
        "CALL(\"x\")",
        "1+TEXT(EXEC(\"x\"),\"0\")",
        "REGISTER.ID(\"x\",\"y\")",
    ] {
        assert!(
            FormulaTokenizer::new().compile_cell(formula).is_err(),
            "{formula}"
        );
    }
}
