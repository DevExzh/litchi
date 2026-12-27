//! Comparisons in COUNTIF, SUMIF, AVERAGEIF and their multi-condition variants.

use std::cell::OnceCell;
use std::cmp::Ordering;

use litchi_core::sheet::{CellValue, Result};

use super::{CriteriaOperator as Op, split_operator, text_cmp, text_equal, wildcard_match};
use crate::engine::{
    EvalCtx,
    bin_op::{NumberContext, decimal_equal, parse_number},
    evaluate_expression,
    info::error_type_code,
    is_blank, to_number,
};
use crate::parser::Expr;

enum Operand {
    Blank,
    Number(f64),
    Date(crate::engine::date_time::MonthDay),
    Boolean(bool),
    Error(i64),
    Text(String),
    Pattern(String),
}

pub(crate) struct Condition {
    op: Op,
    rhs: Operand,
    numbers: NumberContext,
    calendar: OnceCell<Option<(i64, i64, i64)>>,
}

impl Condition {
    pub(crate) fn evaluate(ctx: EvalCtx<'_>, sheet: &str, expr: &Expr) -> Result<Self> {
        let numbers = ctx.into();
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
                } else {
                    match parse_number(rest, numbers) {
                        Ok(Some(n)) => Operand::Number(n),
                        Err(date) => Operand::Date(date),
                        Ok(None) if matches!(op, Op::Eq | Op::Ne) && rest.contains(['*', '?']) => {
                            Operand::Pattern(super::excel_pattern(rest).into_owned())
                        },
                        Ok(None) => Operand::Text(rest.to_owned()),
                    }
                }
            },
            _ => Operand::Number(to_number(&value).ok_or(crate::UNSUPPORTED_FORMULA)?),
        };
        Ok(Self {
            op,
            rhs,
            numbers,
            calendar: OnceCell::new(),
        })
    }

    // Reject a different month or day before converting each date in a
    // column to a serial. The common parser still verifies every candidate.
    fn different_date(&self, text: &str, target: f64) -> bool {
        let b = text.as_bytes();
        if !(8..=10).contains(&b.len()) || b[b.len() - 5] != b'/' || target.fract() != 0.0 {
            return false;
        }
        let Some((m, d)) = text[..b.len() - 5].split_once('/') else {
            return false;
        };
        let Some((_, month, day)) = self.calendar.get_or_init(|| {
            crate::engine::date_time::helpers::calendar_parts(target, self.numbers.date1904)
        }) else {
            return false;
        };
        m.parse::<u8>().is_ok_and(|v| i64::from(v) != *month)
            || d.parse::<u8>().is_ok_and(|v| i64::from(v) != *day)
    }

    pub(crate) fn matches(&self, value: &CellValue) -> Result<bool> {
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
                if self.different_date(s, *n) {
                    return Ok(false);
                }
                match parse_number(s, self.numbers) {
                    Ok(number) => number.and_then(|v| number_order(v, n)),
                    Err(date) => date.compare(*n, self.numbers.date1904, true)?,
                }
            },
            (Operand::Date(date), CellValue::String(s)) if matches!(self.op, Op::Eq) => {
                match parse_number(s, self.numbers) {
                    Ok(Some(n)) => date.compare(n, self.numbers.date1904, true)?,
                    Ok(None) => None,
                    Err(other) => (other == *date).then_some(Ordering::Equal),
                }
            },
            (Operand::Date(date), v) => match to_number(v) {
                Some(n) => {
                    date.compare(n, self.numbers.date1904, matches!(self.op, Op::Eq | Op::Ne))?
                },
                None => None,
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
        Ok(match self.op {
            Op::Eq => order == Some(Ordering::Equal),
            Op::Ne => order != Some(Ordering::Equal),
            Op::Gt => order == Some(Ordering::Greater),
            Op::Ge => order.is_some_and(Ordering::is_ge),
            Op::Lt => order == Some(Ordering::Less),
            Op::Le => order.is_some_and(Ordering::is_le),
        })
    }
}
