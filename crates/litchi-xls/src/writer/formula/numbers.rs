//! Numeric literals and their enclosing expression groups.

use super::{Error, Ptg};

/// The writer normally elides grouping parentheses. Keep the groups around
/// integers too large for PtgInt so a dumped PtgNum and its written PtgParen
/// replay together, without changing the encoding of existing decimal input.
#[derive(Default)]
pub(super) struct Numbers {
    depth: usize,
    grouped_integer: usize,
}

impl Numbers {
    pub(super) fn open_group(&mut self) {
        self.depth += 1;
    }

    pub(super) fn token(&mut self, literal: &str) -> Result<Ptg, Error> {
        if let Ok(value) = literal.parse::<u16>() {
            return Ok(Ptg::Int(value));
        }
        let value = literal
            .parse::<f64>()
            .map_err(|_| Error::InvalidData(format!("Invalid number: {literal}")))?;
        if !literal.contains('.') {
            if !value.is_finite() {
                return Err(Error::InvalidFormula("Number is out of range".into()));
            }
            self.grouped_integer = self.depth;
        }
        Ok(Ptg::Num(value))
    }

    /// Only non-call parentheses contribute to the depth. Closing a group
    /// leaves its integer in every enclosing group, but not in a sibling.
    pub(super) fn close_group(&mut self, tokens: &[Ptg]) -> bool {
        self.depth -= 1;
        let keep = self.grouped_integer > self.depth;
        self.grouped_integer = self.grouped_integer.min(self.depth);
        // The native renderer wraps every binary expression, even one
        // already wrapped by PtgParen. Recompiling that spelling must not
        // add a second pair to the same binary operand.
        keep && !matches!(
            tokens,
            [
                ..,
                Ptg::Add
                    | Ptg::Sub
                    | Ptg::Mul
                    | Ptg::Div
                    | Ptg::Power
                    | Ptg::Concat
                    | Ptg::Lt
                    | Ptg::Le
                    | Ptg::Eq
                    | Ptg::Ge
                    | Ptg::Gt
                    | Ptg::Ne
                    | Ptg::Range,
                Ptg::Paren,
            ]
        )
    }
}

#[test]
fn whole_numbers_preserve_only_their_own_groups() {
    let tokenizer = super::FormulaTokenizer::new();
    for (formula, groups) in [
        ("ROUND((A1/1000000.0)*100,2)", 0),
        ("ROUND((A1/1000000)*100,2)", 1),
        ("((65536))+(65535)", 2),
        ("SUM(100000,(1+2))", 0),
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
        let rendered = crate::formula::render_formula(&encoded, None).unwrap();
        assert_eq!(tokenizer.compile_cell(&rendered[1..]).unwrap(), encoded);
    }
}
