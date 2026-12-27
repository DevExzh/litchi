//! Encode small whole numbers as PtgInt and other numbers as PtgNum.

use super::{Error, Ptg};

/// Refuse a number that no BIFF8 number holds, which other readers of
/// formula text round to zero.
pub(super) fn check(formula: &str) -> Result<(), Error> {
    if !formula.contains("E-") && !formula.contains("e-") {
        return Ok(());
    }
    match super::FormulaTokenizer::new().parse(formula) {
        Err(Error::InvalidFormula(message)) if message == OUT_OF_RANGE => {
            Err(Error::InvalidFormula(message))
        },
        _ => Ok(()),
    }
}

const OUT_OF_RANGE: &str = "Number is out of range";

pub(super) fn read(chars: &[char], pos: &mut usize) -> Result<Ptg, Error> {
    let start = *pos;
    while chars
        .get(*pos)
        .is_some_and(|c| c.is_ascii_digit() || *c == '.')
    {
        *pos += 1;
    }
    let end = *pos;
    if matches!(chars.get(*pos), Some('e' | 'E')) {
        *pos += 1;
        if matches!(chars.get(*pos), Some('+' | '-')) {
            *pos += 1;
        }
        while chars.get(*pos).is_some_and(char::is_ascii_digit) {
            *pos += 1;
        }
    }
    let literal: String = chars[start..*pos].iter().collect();
    if let Ok(value) = literal.parse::<u16>() {
        return Ok(Ptg::Int(value));
    }
    let value = literal
        .parse::<f64>()
        .map_err(|_| Error::InvalidData(format!("Invalid number: {literal}")))?;
    if (!value.is_finite() && (*pos != end || !literal.contains('.')))
        || (value == 0.0 && *pos != end && chars[start..end].iter().any(|c| matches!(c, '1'..='9')))
    {
        return Err(Error::InvalidFormula(OUT_OF_RANGE.into()));
    }
    Ok(Ptg::Num(value))
}

#[test]
fn each_written_group_has_a_token_regardless_of_the_number() {
    let tokenizer = super::FormulaTokenizer::new();
    for (formula, groups) in [
        ("ROUND((A1/1000000.0)*100,2)", 1),
        ("ROUND((A1/1000000)*100,2)", 1),
        ("((65536))+(65535)", 3),
        ("SUM(100000,(1+2))", 1),
        ("SUM(((1+2)),(A1))", 3),
    ] {
        let tokens = tokenizer.tokenize(formula).unwrap();
        let count = tokens.iter().filter(|t| matches!(t, Ptg::Paren)).count();
        assert_eq!(count, groups, "{formula}");
    }
}

#[test]
fn rendering_a_grouped_binary_does_not_accumulate_parentheses() {
    let tokenizer = super::FormulaTokenizer::new();
    for expression in ["(999999+1.001)", "((A1/1000000)*100)"] {
        let encoded = tokenizer.compile_cell(expression).unwrap();
        let rendered = crate::formula::render_cell(&encoded, None).unwrap();
        assert_eq!(tokenizer.compile_cell(rendered.display()).unwrap(), encoded);
    }
}

#[test]
fn large_exponents_in_nested_expressions_round_trip() {
    let tokenizer = super::FormulaTokenizer::new();
    let long = format!("(A1+1)*{}", 1.7e308_f64);
    let bytes = tokenizer.compile_cell(&long).unwrap();
    let rendered = crate::formula::render_cell(&bytes, None).unwrap();
    assert_eq!(rendered.display(), "(A1+1)*1.7E+308");
    assert_eq!(tokenizer.compile_cell(rendered.display()).unwrap(), bytes);
    for invalid in ["2E", "3E+", "1E-400", "1E309"] {
        assert!(tokenizer.compile_cell(invalid).is_err());
    }
}
