use crate::engine::{EvalCtx, evaluate_expression, to_bool, to_number, to_text};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

const MAX_FIXED_DECIMALS: i32 = 30;

pub(crate) fn eval_fixed(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 3 {
        return Ok(CellValue::Error(
            "FIXED expects 1 to 3 arguments (number, [decimals], [no_commas])".to_string(),
        ));
    }

    let number_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let number = match to_number(&number_val) {
        Some(n) => n,
        None => return Ok(CellValue::Error("FIXED number is not numeric".to_string())),
    };

    let decimals = if args.len() >= 2 {
        let dec_val = evaluate_expression(ctx, current_sheet, &args[1])?;
        match to_number(&dec_val) {
            Some(n) => n.trunc() as i32,
            None => {
                return Ok(CellValue::Error(
                    "FIXED decimals is not numeric".to_string(),
                ));
            },
        }
    } else {
        2
    };
    let decimals = decimals.clamp(-MAX_FIXED_DECIMALS, MAX_FIXED_DECIMALS);

    let no_commas = if args.len() == 3 {
        let flag_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        to_bool(&flag_val)
    } else {
        false
    };

    let rounded = round_to_decimal_places(number, decimals);
    let display_decimals = decimals.max(0) as usize;
    let formatted = format_number_text(rounded, display_decimals, !no_commas);
    Ok(CellValue::String(formatted))
}

pub(crate) fn eval_dollar(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(
            "DOLLAR expects 1 or 2 arguments (number, [decimals])".to_string(),
        ));
    }

    let number_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let number = match to_number(&number_val) {
        Some(n) => n,
        None => return Ok(CellValue::Error("DOLLAR number is not numeric".to_string())),
    };

    let decimals = if args.len() == 2 {
        let dec_val = evaluate_expression(ctx, current_sheet, &args[1])?;
        match to_number(&dec_val) {
            Some(n) => n.trunc() as i32,
            None => {
                return Ok(CellValue::Error(
                    "DOLLAR decimals is not numeric".to_string(),
                ));
            },
        }
    } else {
        2
    };
    let decimals = decimals.clamp(-MAX_FIXED_DECIMALS, MAX_FIXED_DECIMALS);

    let rounded = round_to_decimal_places(number, decimals);
    let display_decimals = decimals.max(0) as usize;
    // DOLLAR follows the workbook's regional currency. Both UK and
    // US English use the same decimal and thousands separators.
    let symbol = match ctx.current_country_code() {
        Some(44) => "£",
        _ => "$",
    };
    let text = format_currency_text(rounded, display_decimals, symbol);
    Ok(CellValue::String(text))
}

pub(crate) fn eval_usdollar(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    eval_legacy_currency(ctx, current_sheet, args, "$", 2, "USDOLLAR")
}

pub(crate) fn eval_yen(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    eval_legacy_currency(ctx, current_sheet, args, "¥", 0, "YEN")
}

/// Shared implementation for the legacy East Asian currency functions
/// USDOLLAR and YEN (ECMA-376 §18.17.7.352 / §18.17.7.372). Unlike DOLLAR,
/// negative values use the parenthesized accounting convention, e.g.
/// `($1,234.57)`; the symbol and the default decimals differ per function.
fn eval_legacy_currency(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    symbol: &str,
    default_decimals: i32,
    func_name: &str,
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(format!(
            "{func_name} expects 1 or 2 arguments (number, [decimals])"
        )));
    }

    let number_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let number = match to_number(&number_val) {
        Some(n) => n,
        None => {
            return Ok(CellValue::Error(format!(
                "{func_name} number is not numeric"
            )));
        },
    };

    let decimals = if args.len() == 2 {
        let dec_val = evaluate_expression(ctx, current_sheet, &args[1])?;
        match to_number(&dec_val) {
            Some(n) => n.trunc() as i32,
            None => {
                return Ok(CellValue::Error(format!(
                    "{func_name} decimals is not numeric"
                )));
            },
        }
    } else {
        default_decimals
    };
    let decimals = decimals.clamp(-MAX_FIXED_DECIMALS, MAX_FIXED_DECIMALS);

    let rounded = round_to_decimal_places(number, decimals);
    let display_decimals = decimals.max(0) as usize;
    let core = format_abs_value(rounded.abs(), display_decimals, true);
    let text = if rounded.is_sign_negative() {
        format!("({symbol}{core})")
    } else {
        format!("{symbol}{core}")
    };
    Ok(CellValue::String(text))
}

pub(crate) fn eval_text(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "TEXT expects 2 arguments (value, format_text)".to_string(),
        ));
    }

    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    let format_expr = evaluate_expression(ctx, current_sheet, &args[1])?;
    let format_text = to_text(&format_expr);
    if format_text.is_empty() {
        return Ok(CellValue::Error(
            "TEXT format_text must not be empty".to_string(),
        ));
    }

    let value = match value {
        CellValue::Empty => CellValue::Int(0),
        CellValue::Error(_) => return Ok(value),
        CellValue::String(ref text) if format_text == "@" || !format_text.contains('@') => {
            crate::engine::bin_op::numeric_text(text, ctx.is_1904_date_system())?
                .map(|n| {
                    // Under @, a fraction below one has nine decimal
                    // places available after the leading "0.".
                    if format_text == "@" && (1e-9..1.0).contains(&n) {
                        CellValue::Float(round_to_decimal_places(n, 9))
                    } else {
                        CellValue::DateTime(n)
                    }
                })
                .unwrap_or(value)
        },
        CellValue::Bool(_) => return Ok(CellValue::String(to_text(&value))),
        CellValue::Formula { .. } => {
            return Ok(CellValue::Error("#VALUE!".into()));
        },
        value => value,
    };
    Ok(CellValue::String(
        litchi_sheet::number_format::display(&value, &format_text, ctx.is_1904_date_system())
            .to_string(),
    ))
}

fn round_to_decimal_places(value: f64, decimals: i32) -> f64 {
    if decimals >= 0 {
        let factor = 10f64.powi(decimals);
        if factor.is_infinite() {
            return value;
        }
        (value * factor).round() / factor
    } else {
        let factor = 10f64.powi(-decimals);
        if factor.is_infinite() {
            return 0.0;
        }
        (value / factor).round() * factor
    }
}

fn format_number_text(value: f64, decimals: usize, use_commas: bool) -> String {
    let sign = if value.is_sign_negative() { "-" } else { "" };
    let core = format_abs_value(value.abs(), decimals, use_commas);
    format!("{sign}{core}")
}

fn format_currency_text(value: f64, decimals: usize, currency_symbol: &str) -> String {
    let sign = if value.is_sign_negative() { "-" } else { "" };
    let core = format_abs_value(value.abs(), decimals, true);
    format!("{sign}{currency_symbol}{core}")
}

fn format_abs_value(abs_value: f64, decimals: usize, use_commas: bool) -> String {
    let formatted = format!("{:.*}", decimals, abs_value);
    if !use_commas {
        return formatted;
    }

    let mut parts = formatted.splitn(2, '.');
    let int_part = parts.next().unwrap_or("");
    let frac_part = parts.next();
    let int_with_commas = insert_commas(int_part);

    if let Some(frac) = frac_part {
        if decimals > 0 {
            format!("{}.{}", int_with_commas, frac)
        } else {
            int_with_commas
        }
    } else {
        int_with_commas
    }
}

fn insert_commas(digits: &str) -> String {
    if digits.len() <= 3 {
        return digits.to_string();
    }
    let mut result = String::with_capacity(digits.len() + digits.len() / 3);
    let chars: Vec<char> = digits.chars().collect();
    for (idx, ch) in chars.iter().enumerate() {
        if idx > 0 && (chars.len() - idx).is_multiple_of(3) {
            result.push(',');
        }
        result.push(*ch);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::engine::test_helpers::TestEngine;
    use crate::parser::Expr;

    fn num_expr(n: f64) -> Expr {
        if n == n.floor() {
            Expr::Literal(CellValue::Int(n as i64))
        } else {
            Expr::Literal(CellValue::Float(n))
        }
    }

    fn str_expr(s: &str) -> Expr {
        Expr::Literal(CellValue::String(s.to_string()))
    }

    #[test]
    fn test_eval_fixed_default() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567)];
        let result = eval_fixed(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("1,234.57".to_string()));
    }

    #[test]
    fn test_eval_fixed_custom_decimals() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567), Expr::Literal(CellValue::Int(1))];
        let result = eval_fixed(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("1,234.6".to_string()));
    }

    #[test]
    fn test_eval_fixed_no_commas() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            num_expr(1234.567),
            Expr::Literal(CellValue::Int(2)),
            Expr::Literal(CellValue::Bool(true)),
        ];
        let result = eval_fixed(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("1234.57".to_string()));
    }

    #[test]
    fn test_eval_fixed_negative() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-1234.5)];
        let result = eval_fixed(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("-1,234.50".to_string()));
    }

    #[test]
    fn test_eval_fixed_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_fixed(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 to 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_dollar_default() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567)];
        let result = eval_dollar(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("$1,234.57".to_string()));
    }

    #[test]
    fn test_eval_dollar_custom_decimals() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567), Expr::Literal(CellValue::Int(0))];
        let result = eval_dollar(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("$1,235".to_string()));
    }

    #[test]
    fn test_eval_dollar_negative() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-1234.5)];
        let result = eval_dollar(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("-$1,234.50".to_string()));
    }

    #[test]
    fn test_eval_dollar_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_dollar(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 or 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_usdollar_default() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567)];
        let result = eval_usdollar(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("$1,234.57".to_string()));
    }

    #[test]
    fn test_eval_usdollar_negative_parenthesized() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-1234.567), Expr::Literal(CellValue::Int(2))];
        let result = eval_usdollar(ctx, "Sheet1", &args).unwrap();
        // ECMA-376 USDOLLAR uses the accounting-style parenthesized negative.
        assert_eq!(result, CellValue::String("($1,234.57)".to_string()));
    }

    #[test]
    fn test_eval_usdollar_negative_decimals_round_left() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567), Expr::Literal(CellValue::Int(-2))];
        let result = eval_usdollar(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("$1,200".to_string()));
    }

    #[test]
    fn test_eval_usdollar_non_numeric() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("abc")];
        let result = eval_usdollar(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("not numeric")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_yen_default_zero_decimals() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567)];
        let result = eval_yen(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("¥1,235".to_string()));
    }

    #[test]
    fn test_eval_yen_custom_decimals() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.567), Expr::Literal(CellValue::Int(2))];
        let result = eval_yen(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("¥1,234.57".to_string()));
    }

    #[test]
    fn test_eval_yen_negative_parenthesized() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-1234.567)];
        let result = eval_yen(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("(¥1,235)".to_string()));
    }

    #[test]
    fn test_eval_yen_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_yen(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 or 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_text_number_simple() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.5), str_expr("0.00")];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("1234.50".to_string()));
    }

    #[test]
    fn test_eval_text_number_integer() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1234.5), str_expr("0")];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        // Excel rounds a half away from zero.
        assert_eq!(result, CellValue::String("1235".to_string()));
    }

    fn text(value: f64, format: &str) -> CellValue {
        let engine = TestEngine::new();
        eval_text(engine.ctx(), "Sheet1", &[num_expr(value), str_expr(format)]).unwrap()
    }

    #[test]
    fn test_eval_text_keeps_point_without_decimals() {
        assert_eq!(text(5.0, "0.##"), CellValue::String("5.".to_string()));
        assert_eq!(text(5.0, "#.##"), CellValue::String("5.".to_string()));
    }

    #[test]
    fn test_eval_text_counts_weekdays_from_a_sunday() {
        assert_eq!(text(1.0, "dddd"), CellValue::String("Sunday".to_string()));
        assert_eq!(
            text(60.0, "dddd"),
            CellValue::String("Wednesday".to_string())
        );
    }

    #[test]
    fn test_eval_text_shows_serial_zero_as_day_zero() {
        assert_eq!(
            text(0.0, "m/d/yyyy"),
            CellValue::String("1/0/1900".to_string())
        );
        assert_eq!(text(0.12345, "m"), CellValue::String("1".to_string()));
    }

    #[test]
    fn test_eval_text_pads_question_marks_with_spaces() {
        assert_eq!(text(5.0, "??0"), CellValue::String("  5".to_string()));
    }

    #[test]
    fn test_eval_text_limits_large_numbers_to_fifteen_digits() {
        assert_eq!(
            text(1_234_567_890_123_456.0, "General"),
            CellValue::String("1.23457E+15".to_string())
        );
        assert_eq!(
            text(2f64.powi(60), "0"),
            CellValue::String("1152921504606850000".to_string())
        );
    }

    #[test]
    fn test_eval_text_string() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), str_expr("@")];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("hello".to_string()));
    }

    #[test]
    fn test_eval_text_string_with_prefix() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        // Simple format patterns without 4th section just return string as-is
        let args = vec![str_expr("hello"), str_expr("@")];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("hello".to_string()));
    }

    #[test]
    fn test_eval_text_empty_format() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(123.0), str_expr("")];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("must not be empty")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_text_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(123.0)];
        let result = eval_text(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2 arguments")),
            _ => panic!("Expected Error"),
        }
    }
}
