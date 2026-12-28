use litchi_core::sheet::{CellValue, Result};

use super::super::parser::BinaryOp;
use super::{to_number, to_text};

/// Numeric conversion uses the same regional currency as DOLLAR.
#[derive(Clone, Copy, Default)]
pub(super) struct NumberContext {
    pub(super) date1904: bool,
    pounds: bool,
}

impl From<super::EvalCtx<'_>> for NumberContext {
    fn from(ctx: super::EvalCtx<'_>) -> Self {
        Self {
            date1904: ctx.is_1904_date_system(),
            pounds: ctx.current_country_code() == Some(44),
        }
    }
}

impl NumberContext {
    pub(super) fn currency(self) -> &'static str {
        if self.pounds { "£" } else { "$" }
    }
}

pub(crate) fn eval_binary_op(
    op: BinaryOp,
    left: CellValue,
    right: CellValue,
    context: NumberContext,
) -> Result<CellValue> {
    // A spreadsheet error operand propagates, the left one first.
    if let CellValue::Error(error) = &left {
        return Ok(CellValue::Error(error.clone()));
    }
    if let CellValue::Error(error) = &right {
        return Ok(CellValue::Error(error.clone()));
    }
    Ok(match op {
        BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div => {
            let (Some(ln), Some(rn)) = (arithmetic(&left, context)?, arithmetic(&right, context)?)
            else {
                return Ok(CellValue::Error("#VALUE!".to_string()));
            };

            let result = match op {
                BinaryOp::Add => ln + rn,
                BinaryOp::Sub => ln - rn,
                BinaryOp::Mul => ln * rn,
                BinaryOp::Div => {
                    if rn == 0.0 {
                        return Ok(CellValue::Error("#DIV/0!".to_string()));
                    }
                    ln / rn
                },
                _ => unreachable!(),
            };
            if !result.is_finite() {
                return Ok(CellValue::Error("#NUM!".to_string()));
            }

            // For now, always return a Float result. We can refine this later to
            // preserve integer types when possible.
            CellValue::Float(result)
        },
        BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Gt | BinaryOp::Ge | BinaryOp::Lt | BinaryOp::Le => {
            eval_comparison(op, left, right)
        },
    })
}

/// An arithmetic operand as Excel coerces it: a blank is 0, a boolean 1 or
/// 0, and recognized numeric, time and date text become numbers.
pub(super) fn arithmetic(value: &CellValue, context: NumberContext) -> Result<Option<f64>> {
    Ok(match value {
        CellValue::Empty => Some(0.0),
        CellValue::Bool(value) => Some(if *value { 1.0 } else { 0.0 }),
        CellValue::String(text) => numeric_text(text, context)?,
        other => to_number(other),
    })
}

pub(super) fn numeric_text(text: &str, context: NumberContext) -> Result<Option<f64>> {
    parse_number(text, context).map_err(|_| crate::UNSUPPORTED_FORMULA)
}

pub(super) fn parse_number(
    text: &str,
    context: NumberContext,
) -> std::result::Result<Option<f64>, super::date_time::MonthDay> {
    // Excel trims only ordinary spaces. Other whitespace stays part of
    // the cell text, including nonbreaking spaces from pasted values.
    let text = text.trim_matches(' ');
    // Numeric criteria can scan the same text column thousands of times.
    // Only digits, numeric prefixes or month names can start a number.
    if let Some(first) = text.as_bytes().first()
        && first.is_ascii_alphabetic()
        && (text.len() > 14
            || !matches!(
                first.to_ascii_lowercase(),
                b'j' | b'f' | b'm' | b'a' | b's' | b'o' | b'n' | b'd'
            ))
    {
        return Ok(None);
    }
    if let Some(n) = known_number(text, context) {
        return Ok(Some(n));
    }
    if let Some(date) = super::date_time::MonthDay::parse(text) {
        return Err(date);
    }
    Ok(None)
}

fn known_number(text: &str, context: NumberContext) -> Option<f64> {
    match text.as_bytes().first()? {
        b'0'..=b'9' | b'.' | b'+' | b'-' | b'(' | b'%' => {},
        _ if text.starts_with(context.currency()) || text.starts_with('€') => {},
        b if b.is_ascii_alphabetic()
            && text.len() <= 14
            && text.ends_with(|c: char| c.is_ascii_digit()) =>
        {
            return super::date_time::serial_from_text(text, context.date1904);
        },
        _ => return None,
    }
    if let Ok(n) = text.parse::<f64>() {
        return n.is_finite().then_some(n);
    }
    if text.contains(['/', ':', '-', ' '])
        && !text.chars().any(|c| c != ' ' && c.is_whitespace())
        && let Some(serial) = super::date_time::serial_from_text(text, context.date1904)
    {
        return Some(serial);
    }
    formatted_number(text, context).filter(|n| n.is_finite())
}

fn formatted_number(mut text: &str, context: NumberContext) -> Option<f64> {
    // A single sign (including accounting parentheses) can go on either
    // side of the currency symbol. Percent and currency are exclusive.
    let mut negative = false;
    let mut signed = false;
    let mut currency = false;
    let mut percent = text.ends_with('%');
    if percent {
        text = text[..text.len() - 1].trim_end_matches(' ');
    }
    loop {
        match text.as_bytes().first()? {
            b'+' | b'-' if !signed => {
                signed = true;
                negative = text.starts_with('-');
                text = &text[1..];
            },
            b'(' if !signed => {
                signed = true;
                negative = true;
                text = text[1..].strip_suffix(')')?.trim_matches(' ');
            },
            b'%' if !percent && !currency => {
                percent = true;
                text = text[1..].trim_start_matches(' ');
            },
            _ if !currency && !percent => {
                let Some(rest) = text
                    .strip_prefix(context.currency())
                    .or_else(|| text.strip_prefix('€'))
                else {
                    break;
                };
                currency = true;
                text = rest.trim_start_matches(' ');
            },
            _ => break,
        }
    }
    if !currency
        && !percent
        && let Some(rest) = text.strip_suffix('%')
    {
        text = rest.trim_end_matches(' ');
        percent = true;
    }
    if !matches!(text.as_bytes().first()?, b'0'..=b'9' | b'.') {
        return None;
    }
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    let n = if let Some((whole, fraction)) = text.split_once(' ') {
        let (num, den) = fraction.split_once('/')?;
        if !digits(whole) || !digits(num) || !digits(den) {
            return None;
        }
        whole.parse::<f64>().ok()? + num.parse::<f64>().ok()? / den.parse::<f64>().ok()?
    } else if text.contains(',') {
        let end = text.find(['.', 'e', 'E']).unwrap_or(text.len());
        let mut groups = text[..end].split(',');
        let first = groups.next()?;
        if first.len() > 3
            || !digits(first)
            || !groups.all(|s| s.len() == 3 && digits(s))
            || text[end..].contains(',')
        {
            return None;
        }
        text.replace(',', "").parse::<f64>().ok()?
    } else {
        text.parse::<f64>().ok()?
    };
    let n = if negative { -n } else { n };
    Some(if percent { n / 100.0 } else { n })
}

/// Compare at 15 significant decimal digits. A fixed tolerance would
/// make distinct small values equal to zero. Only close, unequal numbers
/// need decimal conversion.
pub(super) fn decimal_equal(left: f64, right: f64) -> bool {
    left == right
        || ((left - right).abs() <= left.abs().max(right.abs()) * 1e-14
            && format!("{left:.14e}") == format!("{right:.14e}"))
}

/// Excel's comparison: numbers sort before text, text before booleans; text
/// compares without case; a blank compares as 0, empty text or FALSE,
/// whichever matches the other operand.
fn eval_comparison(op: BinaryOp, left: CellValue, right: CellValue) -> CellValue {
    use std::cmp::Ordering;

    #[derive(PartialEq, PartialOrd)]
    enum Key {
        Number(f64),
        Text(String),
        Bool(bool),
    }
    fn rank(key: &Key) -> u8 {
        match key {
            Key::Number(_) => 0,
            Key::Text(_) => 1,
            Key::Bool(_) => 2,
        }
    }
    fn key(value: &CellValue, other: &CellValue) -> Key {
        match value {
            CellValue::Empty => match other {
                CellValue::String(_) => Key::Text(String::new()),
                CellValue::Bool(_) => Key::Bool(false),
                _ => Key::Number(0.0),
            },
            CellValue::Bool(value) => Key::Bool(*value),
            CellValue::String(text) => Key::Text(text.to_lowercase()),
            other => match to_number(other) {
                Some(number) => Key::Number(number),
                None => Key::Text(to_text(other).to_lowercase()),
            },
        }
    }

    let (lk, rk) = (key(&left, &right), key(&right, &left));
    let ordering = match (&lk, &rk) {
        (Key::Number(l), Key::Number(r)) => {
            if decimal_equal(*l, *r) {
                Ordering::Equal
            } else {
                l.partial_cmp(r).unwrap_or(Ordering::Equal)
            }
        },
        (Key::Text(l), Key::Text(r)) => super::criteria::text_cmp(l, r),
        (Key::Bool(l), Key::Bool(r)) => l.cmp(r),
        _ => rank(&lk).cmp(&rank(&rk)),
    };
    let result = match op {
        BinaryOp::Eq => ordering == Ordering::Equal,
        BinaryOp::Ne => ordering != Ordering::Equal,
        BinaryOp::Gt => ordering == Ordering::Greater,
        BinaryOp::Ge => ordering != Ordering::Less,
        BinaryOp::Lt => ordering == Ordering::Less,
        BinaryOp::Le => ordering != Ordering::Greater,
        _ => unreachable!(),
    };

    CellValue::Bool(result)
}

#[cfg(test)]
mod tests {
    use crate::parser::BinaryOp;
    use litchi_core::sheet::CellValue;

    fn eval_binary_op(op: BinaryOp, left: CellValue, right: CellValue) -> CellValue {
        super::eval_binary_op(op, left, right, Default::default()).unwrap()
    }

    #[test]
    fn excel_coercion_and_ordering() {
        let num = |value: CellValue| match value {
            CellValue::Float(value) => value,
            other => panic!("expected a number, got {other:?}"),
        };
        assert_eq!(
            num(eval_binary_op(
                BinaryOp::Add,
                CellValue::Empty,
                CellValue::Int(1)
            )),
            1.0
        );
        assert_eq!(
            num(eval_binary_op(
                BinaryOp::Mul,
                CellValue::Bool(true),
                CellValue::String(" 2.5 ".into())
            )),
            2.5
        );
        assert_eq!(
            eval_binary_op(
                BinaryOp::Add,
                CellValue::Error("#N/A".into()),
                CellValue::Int(1)
            ),
            CellValue::Error("#N/A".into())
        );
        let cmp = |op, l, r| eval_binary_op(op, l, r) == CellValue::Bool(true);
        assert!(cmp(
            BinaryOp::Eq,
            CellValue::String("abc".into()),
            CellValue::String("ABC".into())
        ));
        assert!(cmp(
            BinaryOp::Lt,
            CellValue::Int(99),
            CellValue::String("1".into())
        ));
        assert!(cmp(
            BinaryOp::Gt,
            CellValue::Bool(false),
            CellValue::String("TRUE".into())
        ));
        assert!(cmp(BinaryOp::Eq, CellValue::Empty, CellValue::Int(0)));
        assert!(cmp(BinaryOp::Eq, CellValue::Empty, CellValue::Bool(false)));
        assert!(cmp(
            BinaryOp::Eq,
            CellValue::Empty,
            CellValue::String(String::new())
        ));
    }

    #[test]
    fn test_eval_binary_op_add() {
        let result = eval_binary_op(BinaryOp::Add, CellValue::Int(5), CellValue::Int(3));
        match result {
            CellValue::Float(v) => assert_eq!(v, 8.0),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_binary_op_sub() {
        let result = eval_binary_op(BinaryOp::Sub, CellValue::Int(10), CellValue::Int(4));
        match result {
            CellValue::Float(v) => assert_eq!(v, 6.0),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_binary_op_mul() {
        let result = eval_binary_op(BinaryOp::Mul, CellValue::Int(6), CellValue::Int(7));
        match result {
            CellValue::Float(v) => assert_eq!(v, 42.0),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_binary_op_div() {
        let result = eval_binary_op(BinaryOp::Div, CellValue::Int(15), CellValue::Int(3));
        match result {
            CellValue::Float(v) => assert_eq!(v, 5.0),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_binary_op_div_by_zero() {
        let result = eval_binary_op(BinaryOp::Div, CellValue::Int(10), CellValue::Int(0));
        match result {
            CellValue::Error(e) => assert_eq!(e, "#DIV/0!"),
            _ => panic!("Expected Error result"),
        }
    }

    #[test]
    fn test_eval_binary_op_non_numeric_left() {
        let result = eval_binary_op(
            BinaryOp::Add,
            CellValue::String("abc".to_string()),
            CellValue::Int(5),
        );
        match result {
            CellValue::Error(e) => assert_eq!(e, "#VALUE!"),
            _ => panic!("Expected Error result"),
        }
    }

    #[test]
    fn test_eval_binary_op_non_numeric_right() {
        let result = eval_binary_op(
            BinaryOp::Add,
            CellValue::Int(5),
            CellValue::String("abc".to_string()),
        );
        match result {
            CellValue::Error(e) => assert_eq!(e, "#VALUE!"),
            _ => panic!("Expected Error result"),
        }
    }

    #[test]
    fn comparisons_preserve_significant_digits_at_decimal_boundaries() {
        for (left, right, expected) in [
            (0.1 + 0.2, 0.3, true),
            (99.999_999_999_999_96, 100.0, true),
            (99.999_999_999_999_94, 100.0, false),
            (100.000_000_000_000_4, 100.0, true),
            (100.000_000_000_000_6, 100.0, false),
            (1e-24, 0.0, false),
            (-1e20, -1e20 + 16_384.0, true),
        ] {
            let a = CellValue::Float(left);
            let b = CellValue::Float(right);
            assert_eq!(
                eval_binary_op(BinaryOp::Eq, a.clone(), b.clone()),
                CellValue::Bool(expected),
                "{left} = {right}"
            );
            assert_eq!(
                eval_binary_op(BinaryOp::Ne, b.clone(), a.clone()),
                CellValue::Bool(!expected),
                "{right} <> {left}"
            );
            assert_eq!(
                eval_binary_op(BinaryOp::Gt, a, b),
                CellValue::Bool(!expected && left > right),
                "{left} > {right}"
            );
        }
    }

    #[test]
    fn test_eval_comparison_eq_numbers() {
        let result = eval_binary_op(BinaryOp::Eq, CellValue::Int(5), CellValue::Int(5));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_ne_numbers() {
        let result = eval_binary_op(BinaryOp::Ne, CellValue::Int(5), CellValue::Int(3));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_gt_numbers() {
        let result = eval_binary_op(BinaryOp::Gt, CellValue::Int(10), CellValue::Int(5));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_lt_numbers() {
        let result = eval_binary_op(BinaryOp::Lt, CellValue::Int(3), CellValue::Int(7));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_ge_numbers() {
        let result = eval_binary_op(BinaryOp::Ge, CellValue::Int(5), CellValue::Int(5));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_le_numbers() {
        let result = eval_binary_op(BinaryOp::Le, CellValue::Int(3), CellValue::Int(5));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_eq_strings() {
        let result = eval_binary_op(
            BinaryOp::Eq,
            CellValue::String("hello".to_string()),
            CellValue::String("hello".to_string()),
        );
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_gt_strings() {
        let result = eval_binary_op(
            BinaryOp::Gt,
            CellValue::String("zebra".to_string()),
            CellValue::String("apple".to_string()),
        );
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_mixed_types() {
        let result = eval_binary_op(BinaryOp::Eq, CellValue::Int(5), CellValue::Float(5.0));
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool result"),
        }
    }

    #[test]
    fn test_eval_comparison_with_error_left() {
        let result = eval_binary_op(
            BinaryOp::Eq,
            CellValue::Error("#REF!".to_string()),
            CellValue::Int(5),
        );
        match result {
            CellValue::Error(e) => assert_eq!(e, "#REF!"),
            _ => panic!("Expected Error result"),
        }
    }

    #[test]
    fn test_eval_comparison_with_error_right() {
        let result = eval_binary_op(
            BinaryOp::Eq,
            CellValue::Int(5),
            CellValue::Error("#VALUE!".to_string()),
        );
        match result {
            CellValue::Error(e) => assert_eq!(e, "#VALUE!"),
            _ => panic!("Expected Error result"),
        }
    }
}
