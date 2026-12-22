use crate::engine::{EvalCtx, evaluate_expression, to_number};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::helpers::{SECONDS_PER_DAY, calendar_parts, coerce_date_value, coerce_time_fraction};

fn date_component(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    name: &str,
    component: fn((i64, i64, i64)) -> i64,
) -> Result<CellValue> {
    let [arg] = args else {
        return Ok(CellValue::Error(format!("{name} expects 1 argument")));
    };
    let value = evaluate_expression(ctx, current_sheet, arg)?;
    if matches!(value, CellValue::Error(_)) {
        return Ok(value);
    }
    let date1904 = ctx.is_1904_date_system();
    let parts = if let Some(n) =
        to_number(&value).or_else(|| matches!(value, CellValue::Empty).then_some(0.0))
    {
        let Some(parts) = calendar_parts(n, date1904) else {
            return Ok(CellValue::Error("#NUM!".to_owned()));
        };
        parts
    } else if let Some(date) = coerce_date_value(&value, date1904) {
        (
            date.year.into(),
            date.civil.month().into(),
            date.civil.day().into(),
        )
    } else {
        return Ok(CellValue::Error(format!(
            "{name} expects a valid date serial or text"
        )));
    };
    Ok(CellValue::Int(component(parts)))
}

pub(crate) fn eval_year(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    date_component(ctx, current_sheet, args, "YEAR", |parts| parts.0)
}

pub(crate) fn eval_month(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    date_component(ctx, current_sheet, args, "MONTH", |parts| parts.1)
}

pub(crate) fn eval_day(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    date_component(ctx, current_sheet, args, "DAY", |parts| parts.2)
}

/// DATESTRING(serial_number) — East Asian date string in the form
/// YYYY年MM月DD日 (ECMA-376 §18.17.7.62).
pub(crate) fn eval_datestring(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error(
            "DATESTRING expects 1 argument".to_string(),
        ));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    let Some(serial) = to_number(&value) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    match calendar_parts(serial, ctx.is_1904_date_system()) {
        Some((year, month, day)) => Ok(CellValue::String(format!(
            "{year:04}年{month:02}月{day:02}日"
        ))),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

pub(crate) fn eval_hour(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("HOUR expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    match coerce_time_fraction(&value) {
        Some(frac) => {
            let seconds = (frac * SECONDS_PER_DAY).rem_euclid(SECONDS_PER_DAY);
            Ok(CellValue::Int((seconds / 3600.0).floor() as i64))
        },
        None => Ok(CellValue::Error(
            "HOUR expects a valid time serial or text".to_string(),
        )),
    }
}

pub(crate) fn eval_minute(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("MINUTE expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    match coerce_time_fraction(&value) {
        Some(frac) => {
            let seconds = (frac * SECONDS_PER_DAY).rem_euclid(SECONDS_PER_DAY);
            let minutes = (seconds / 60.0).floor() as i64 % 60;
            Ok(CellValue::Int(minutes))
        },
        None => Ok(CellValue::Error(
            "MINUTE expects a valid time serial or text".to_string(),
        )),
    }
}

pub(crate) fn eval_second(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("SECOND expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    match coerce_time_fraction(&value) {
        Some(frac) => {
            let seconds = (frac * SECONDS_PER_DAY).rem_euclid(SECONDS_PER_DAY);
            Ok(CellValue::Int((seconds % 60.0).round() as i64))
        },
        None => Ok(CellValue::Error(
            "SECOND expects a valid time serial or text".to_string(),
        )),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::Expr;

    fn num_expr(n: f64) -> Expr {
        if n == n.floor() {
            Expr::Literal(CellValue::Int(n as i64))
        } else {
            Expr::Literal(CellValue::Float(n))
        }
    }

    #[test]
    fn test_eval_year_from_serial() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Excel serial for 2024-03-15 is approximately 45366
        let args = vec![num_expr(45366.0)];
        let result = eval_year(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 2024),
            _ => panic!("Expected Int(2024)"),
        }
    }

    #[test]
    fn test_eval_month_from_serial() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Excel serial for 2024-03-15
        let args = vec![num_expr(45366.0)];
        let result = eval_month(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 3),
            _ => panic!("Expected Int(3)"),
        }
    }

    #[test]
    fn test_eval_day_from_serial() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Excel serial for 2024-03-15
        let args = vec![num_expr(45366.0)];
        let result = eval_day(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 15),
            _ => panic!("Expected Int(15)"),
        }
    }

    #[test]
    fn test_eval_hour() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // 0.5 is 12:00:00 (noon)
        let args = vec![num_expr(0.5)];
        let result = eval_hour(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 12),
            _ => panic!("Expected Int(12)"),
        }
    }

    #[test]
    fn test_eval_hour_with_date() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // 45366.75 is 2024-03-15 18:00:00
        let args = vec![num_expr(45366.75)];
        let result = eval_hour(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 18),
            _ => panic!("Expected Int(18)"),
        }
    }

    #[test]
    fn test_eval_minute() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // 12:30:00 = (12 * 3600 + 30 * 60) / 86400 = 45000 / 86400 = 0.520833333333...
        let args = vec![num_expr(45000.0 / 86400.0)];
        let result = eval_minute(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 30),
            _ => panic!("Expected Int(30)"),
        }
    }

    #[test]
    fn test_eval_second() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // 0.000011574 is approximately 1 second (1/86400)
        let args = vec![num_expr(0.000011574)];
        let result = eval_second(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1),
            _ => panic!("Expected Int(1)"),
        }
    }

    #[test]
    fn test_eval_year_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![];
        let result = eval_year(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 argument")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_hour_invalid() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![Expr::Literal(CellValue::String("not a time".to_string()))];
        let result = eval_hour(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects a valid time")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_datestring_ecma_example() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // ECMA-376 §18.17.7.62: DATESTRING(39448) -> 2008年01月01日
        let args = vec![num_expr(39448.0)];
        let result = eval_datestring(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("2008年01月01日".to_string()));
    }

    #[test]
    fn test_eval_datestring_zero_padded() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Excel serial for 2024-03-15
        let args = vec![num_expr(45366.0)];
        let result = eval_datestring(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("2024年03月15日".to_string()));
    }

    #[test]
    fn test_eval_datestring_ignores_time_fraction() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(45366.75)];
        let result = eval_datestring(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("2024年03月15日".to_string()));
    }

    #[test]
    fn test_eval_datestring_non_numeric() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![Expr::Literal(CellValue::String("abc".to_string()))];
        let result = eval_datestring(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert_eq!(e, "#VALUE!"),
            _ => panic!("Expected #VALUE!, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_datestring_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_datestring(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 argument")),
            _ => panic!("Expected Error"),
        }
    }
}
