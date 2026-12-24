//! Iterative postfix emission for the conditional formatting expression subset.

use super::{
    Error, MAX_CELL_FORMULA_BYTES, Result, compile_atom, find_formula_operator,
    strip_outer_parentheses,
};

pub(super) fn compile(input: &str, rgce: &mut Vec<u8>, rgcb: &mut Vec<u8>) -> Result<()> {
    use crate::formula::ptg_types as ptg;

    // Each operator outside arrays and strings needs at least one token byte.
    // Reject impossible inputs before repeated searches for a top-level split.
    if input.len() > MAX_CELL_FORMULA_BYTES {
        let mut array = false;
        let mut count = 0;
        for byte in input.split('"').step_by(2).flat_map(str::bytes) {
            match byte {
                b'{' => array = true,
                b'}' => array = false,
                b'(' | b'+' | b'-' | b'%' | b'*' | b'/' | b'&' | b'^' | b'=' if !array => {
                    count += 1
                },
                _ => {},
            }
        }
        if count > MAX_CELL_FORMULA_BYTES {
            return Err(Error::InvalidFormula(
                "conditional-format formula exceeds its token limit",
            ));
        }
    }
    enum Step<'a> {
        Parse(&'a str),
        Emit(u8),
    }
    let mut pending = vec![Step::Parse(input)];
    'next: while let Some(step) = pending.pop() {
        let input = match step {
            Step::Emit(token) => {
                rgce.push(token);
                continue;
            },
            Step::Parse(text) => text.trim(),
        };
        if input.is_empty() {
            return Err(Error::InvalidFormula(
                "conditional-format formula has an empty operand",
            ));
        }
        if let Some(inner) = strip_outer_parentheses(input) {
            pending.extend([Step::Emit(ptg::PTG_PAREN), Step::Parse(inner)]);
            continue;
        }
        for operators in [
            ["<>", "<=", ">=", "=", "<", ">"].as_slice(),
            ["&"].as_slice(),
            ["+", "-"].as_slice(),
            ["*", "/"].as_slice(),
            ["^"].as_slice(),
        ] {
            if let Some((offset, operator)) = find_formula_operator(input, operators) {
                let (left, right) = input.split_at(offset);
                let right = &right[operator.len()..];
                let token = match operator {
                    "<>" => ptg::PTG_NE,
                    "<=" => ptg::PTG_LE,
                    ">=" => ptg::PTG_GE,
                    "=" => ptg::PTG_EQ,
                    "<" => ptg::PTG_LT,
                    ">" => ptg::PTG_GT,
                    "&" => ptg::PTG_CONCAT,
                    "+" => ptg::PTG_ADD,
                    "-" => ptg::PTG_SUB,
                    "*" => ptg::PTG_MUL,
                    "/" => ptg::PTG_DIV,
                    "^" => ptg::PTG_POWER,
                    _ => unreachable!("operator was selected from the fixed table"),
                };
                pending.extend([Step::Emit(token), Step::Parse(right), Step::Parse(left)]);
                continue 'next;
            }
        }
        if let Some(rest) = input.strip_prefix('+') {
            pending.extend([Step::Emit(ptg::PTG_UPLUS), Step::Parse(rest)]);
        } else if let Some(rest) = input.strip_prefix('-') {
            pending.extend([Step::Emit(ptg::PTG_UMINUS), Step::Parse(rest)]);
        } else if let Some(rest) = input.strip_suffix('%') {
            pending.extend([Step::Emit(ptg::PTG_PERCENT), Step::Parse(rest)]);
        } else {
            compile_atom(input, rgce, rgcb)?;
        }
    }
    Ok(())
}
