use litchi_core::sheet::{CellValue, Result};

use crate::engine::{
    EvalCtx, evaluate_expression, evaluate_intersection, numeric_inputs, to_number,
};
use crate::parser::Expr;

pub(crate) fn eval_int(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("INT expects 1 argument".to_string()));
    }
    numeric_inputs(ctx, current_sheet, args, |[n]| {
        let integer = n.floor();
        if integer >= i64::MIN as f64 && integer < -(i64::MIN as f64) {
            CellValue::Int(integer as i64)
        } else {
            CellValue::Float(integer)
        }
    })
}

pub(crate) fn eval_abs(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("ABS expects 1 argument".to_string()));
    }
    let value = evaluate_intersection(ctx, current_sheet, &args[0])?;
    match value {
        CellValue::Error(_) => Ok(value),
        CellValue::Int(i) => Ok(i
            .checked_abs()
            .map_or_else(|| CellValue::Float(i.unsigned_abs() as f64), CellValue::Int)),
        other => Ok(
            match crate::engine::bin_op::arithmetic(&other, ctx.is_1904_date_system()) {
                Some(n) => CellValue::Float(n.abs()),
                None => CellValue::Error("#VALUE!".into()),
            },
        ),
    }
}

pub(crate) fn eval_power(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error("POWER expects 2 arguments".to_string()));
    }
    numeric_inputs(ctx, current_sheet, args, |[base, exponent]| {
        if base == 0.0 && exponent < 0.0 {
            return CellValue::Error("#DIV/0!".into());
        }
        if base == 0.0 && exponent == 0.0 {
            return CellValue::Error("#NUM!".into());
        }
        CellValue::Float(base.powf(exponent))
    })
}

pub(crate) fn eval_ln(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    eval_unary_math(ctx, current_sheet, args, "LN", |x| x.ln())
}

pub(crate) fn eval_log10(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    eval_unary_math(ctx, current_sheet, args, "LOG10", |x| x.log10())
}

pub(crate) fn eval_log(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 && args.len() != 2 {
        return Ok(CellValue::Error(
            "LOG expects 1 or 2 arguments (number, [base])".to_string(),
        ));
    }
    numeric_inputs(ctx, current_sheet, args, |[number, base]| {
        let base = if args.len() == 1 { 10.0 } else { base };
        if number <= 0.0 || base <= 0.0 {
            return CellValue::Error("#NUM!".into());
        }
        if base == 1.0 {
            return CellValue::Error("#DIV/0!".into());
        }
        CellValue::Float(number.log(base))
    })
}

pub(crate) fn eval_exp(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    eval_unary_math(ctx, current_sheet, args, "EXP", |x| x.exp())
}

pub(crate) fn eval_sqrt(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    eval_unary_math(ctx, current_sheet, args, "SQRT", |x| x.sqrt())
}

pub(crate) fn eval_sqrtpi(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    eval_unary_math(ctx, current_sheet, args, "SQRTPI", |x| {
        (x * std::f64::consts::PI).sqrt()
    })
}

pub(crate) fn eval_delta(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(
            "DELTA expects 1 or 2 arguments (number, [comparison])".to_string(),
        ));
    }

    let first = evaluate_expression(ctx, current_sheet, &args[0])?;
    let x = match to_number(&first) {
        Some(n) => n,
        None => {
            return Ok(CellValue::Error("DELTA number must be numeric".to_string()));
        },
    };

    let y = if args.len() == 2 {
        let second = evaluate_expression(ctx, current_sheet, &args[1])?;
        match to_number(&second) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error(
                    "DELTA comparison value must be numeric".to_string(),
                ));
            },
        }
    } else {
        0.0
    };

    Ok(CellValue::Int(if x == y { 1 } else { 0 }))
}

pub(crate) fn eval_gestep(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(
            "GESTEP expects 1 or 2 arguments (number, [step])".to_string(),
        ));
    }

    let number_expr = evaluate_expression(ctx, current_sheet, &args[0])?;
    let number = match to_number(&number_expr) {
        Some(n) => n,
        None => {
            return Ok(CellValue::Error(
                "GESTEP number must be numeric".to_string(),
            ));
        },
    };

    let step = if args.len() == 2 {
        let step_expr = evaluate_expression(ctx, current_sheet, &args[1])?;
        match to_number(&step_expr) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error("GESTEP step must be numeric".to_string()));
            },
        }
    } else {
        0.0
    };

    Ok(CellValue::Int(if number >= step { 1 } else { 0 }))
}

/// Trigonometric and other unary math functions share Excel's handling
/// of invalid domains and overflow. Convert to an error at the function
/// boundary so IFERROR and dependent formulas see the same value.
pub(super) fn eval_unary_math(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    name: &str,
    f: impl FnOnce(f64) -> f64,
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error(format!("{name} expects 1 argument")));
    }
    numeric_inputs(ctx, current_sheet, args, |[number]| {
        CellValue::Float(f(number))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn spreadsheet_errors_reach_the_calling_expression() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        for (formula, expected) in [
            ("IFERROR(SQRT(-4),42)", CellValue::Int(42)),
            ("ISERROR(ACOS(2))", CellValue::Bool(true)),
            ("LN(0)+2", CellValue::Error("#NUM!".into())),
            ("EXP(999)", CellValue::Error("#NUM!".into())),
            ("ATANH(1)", CellValue::Error("#NUM!".into())),
            ("SQRT(1/0)", CellValue::Error("#DIV/0!".into())),
            ("POWER(-1,0.5)", CellValue::Error("#NUM!".into())),
            ("POWER(0,-1)", CellValue::Error("#DIV/0!".into())),
            ("POWER(0,0)", CellValue::Error("#NUM!".into())),
            ("LOG(42,1)", CellValue::Error("#DIV/0!".into())),
            ("LOG(1/0,0)", CellValue::Error("#DIV/0!".into())),
            ("ATAN2(#N/A,1/0)", CellValue::Error("#N/A".into())),
            ("ABS(#REF!)", CellValue::Error("#REF!".into())),
            ("INT(1e25)", CellValue::Float(1e25)),
        ] {
            let expr = crate::parser::parse_expression("Sheet1", formula).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{formula}"
            );
        }
    }

    // Helper function to create a simple numeric expression
    fn num_expr(n: f64) -> Expr {
        if n == n.floor() {
            Expr::Literal(CellValue::Int(n as i64))
        } else {
            Expr::Literal(CellValue::Float(n))
        }
    }

    #[test]
    fn abs_promotes_the_minimum_integer_without_overflow() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let args = [Expr::Literal(CellValue::Int(i64::MIN))];
        assert_eq!(
            eval_abs(engine.ctx(), "Sheet1", &args).unwrap(),
            CellValue::Float(2_f64.powi(63))
        );
    }

    #[test]
    fn test_eval_abs_int() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-42.0)];
        let result = eval_abs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 42),
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_abs_float() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-std::f64::consts::PI)];
        let result = eval_abs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - std::f64::consts::PI).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_power() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(2.0), num_expr(3.0)];
        let result = eval_power(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 8.0).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_sqrt() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(16.0)];
        let result = eval_sqrt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 4.0).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_ln() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(std::f64::consts::E)];
        let result = eval_ln(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1.0).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_log10() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1000.0)];
        let result = eval_log10(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 3.0).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_exp() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0)];
        let result = eval_exp(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - std::f64::consts::E).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }

    #[test]
    fn test_eval_int() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(3.7)];
        let result = eval_int(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 3),
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_int_negative() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(-3.7)];
        let result = eval_int(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, -4),
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_delta_equal() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0)];
        let result = eval_delta(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 0), // 5 != 0
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_delta_with_comparison() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0), num_expr(5.0)];
        let result = eval_delta(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1), // 5 == 5
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_gestep() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0), num_expr(3.0)];
        let result = eval_gestep(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1), // 5 >= 3
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_gestep_default() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0)];
        let result = eval_gestep(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1), // 5 >= 0
            _ => panic!("Expected Int result"),
        }
    }

    #[test]
    fn test_eval_sqrtpi() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(2.0)];
        let result = eval_sqrtpi(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - (2.0 * std::f64::consts::PI).sqrt()).abs() < 1e-9),
            _ => panic!("Expected Float result"),
        }
    }
}
