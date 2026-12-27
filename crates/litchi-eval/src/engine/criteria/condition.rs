//! Comparisons in COUNTIF, SUMIF, AVERAGEIF and their multi-condition variants.

use std::cmp::Ordering;

use litchi_core::sheet::{CellValue, Result};

use super::{CriteriaOperator as Op, split_operator, text_cmp, text_equal, wildcard_match};
use crate::engine::{
    EvalCtx,
    bin_op::{decimal_equal, numeric_text},
    evaluate_expression,
    info::error_type_code,
    is_blank, to_number,
};
use crate::parser::Expr;

enum Operand {
    Blank,
    Number(f64),
    Boolean(bool),
    Error(i64),
    Text(String),
    Pattern(String),
}

pub(crate) struct Condition {
    op: Op,
    rhs: Operand,
    date1904: bool,
}

impl Condition {
    pub(crate) fn evaluate(ctx: EvalCtx<'_>, sheet: &str, expr: &Expr) -> Result<Self> {
        let date1904 = ctx.is_1904_date_system();
        let value = evaluate_expression(ctx, sheet, expr)?;
        let mut op = Op::Eq;
        let rhs = match value {
            CellValue::Empty => Operand::Number(0.0),
            CellValue::Bool(b) => Operand::Boolean(b),
            CellValue::Error(e) => {
                Operand::Error(error_type_code(&e).ok_or(crate::UNSUPPORTED_FORMULA)?)
            },
            CellValue::String(s) => {
                let (operator, rest) = split_operator(&s);
                op = operator;
                if !s.is_empty() && rest.is_empty() {
                    Operand::Blank
                } else if rest.eq_ignore_ascii_case("TRUE") || rest.eq_ignore_ascii_case("FALSE") {
                    Operand::Boolean(rest.eq_ignore_ascii_case("TRUE"))
                } else if let Some(code) = error_type_code(rest) {
                    Operand::Error(code)
                } else if rest.trim_start().starts_with('€') {
                    // Excel accepts a euro amount in a cell but treats it
                    // as literal text when supplied as the criterion.
                    Operand::Text(rest.to_owned())
                } else if let Some(n) = numeric_text(rest, date1904) {
                    Operand::Number(n)
                } else if matches!(op, Op::Eq | Op::Ne) && rest.contains(['*', '?']) {
                    Operand::Pattern(super::excel_pattern(rest).into_owned())
                } else {
                    Operand::Text(rest.to_owned())
                }
            },
            _ => Operand::Number(to_number(&value).ok_or(crate::UNSUPPORTED_FORMULA)?),
        };
        Ok(Self { op, rhs, date1904 })
    }

    pub(crate) fn matches(&self, value: &CellValue) -> bool {
        // Only equality converts text in the range to a number. In particular
        // both "=5" and "<>5" select a cell containing the string "05".
        let number_order = |value: f64, target: &f64| {
            if decimal_equal(value, *target) {
                Some(Ordering::Equal)
            } else {
                value.partial_cmp(target)
            }
        };
        let order = match (&self.rhs, value) {
            (Operand::Number(n), CellValue::String(s)) if matches!(self.op, Op::Eq) => {
                numeric_text(s, self.date1904).and_then(|v| number_order(v, n))
            },
            (Operand::Number(n), v) => to_number(v).and_then(|v| number_order(v, n)),
            (Operand::Boolean(b), CellValue::Bool(v)) => Some(v.cmp(b)),
            (Operand::Error(code), CellValue::Error(e)) => error_type_code(e).map(|v| v.cmp(code)),
            (Operand::Blank, CellValue::Empty) if matches!(self.op, Op::Eq | Op::Ne) => {
                Some(Ordering::Equal)
            },
            (Operand::Text(s), v) if s.is_empty() && is_blank(v) => Some(Ordering::Equal),
            (Operand::Pattern(p), CellValue::String(s)) => {
                wildcard_match(p, s).then_some(Ordering::Equal)
            },
            (Operand::Text(t), CellValue::String(s)) if matches!(self.op, Op::Eq | Op::Ne) => {
                text_equal(s, t).then_some(Ordering::Equal)
            },
            (Operand::Text(t), CellValue::String(s)) => Some(text_cmp(s, t)),
            _ => None,
        };
        match self.op {
            Op::Eq => order == Some(Ordering::Equal),
            Op::Ne => order != Some(Ordering::Equal),
            Op::Gt => order == Some(Ordering::Greater),
            Op::Ge => order.is_some_and(Ordering::is_ge),
            Op::Lt => order == Some(Ordering::Less),
            Op::Le => order.is_some_and(Ordering::is_le),
        }
    }
}
