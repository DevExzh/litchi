//! Encode small whole numbers as PtgInt and other numbers as PtgNum.

use super::{Error, Ptg};

pub(super) fn token(literal: &str) -> Result<Ptg, Error> {
    if let Ok(value) = literal.parse::<u16>() {
        return Ok(Ptg::Int(value));
    }
    let value = literal
        .parse::<f64>()
        .map_err(|_| Error::InvalidData(format!("Invalid number: {literal}")))?;
    if !literal.contains('.') && !value.is_finite() {
        return Err(Error::InvalidFormula("Number is out of range".into()));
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
