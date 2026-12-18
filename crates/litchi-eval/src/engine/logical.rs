use litchi_core::sheet::{CellValue, Result};

use super::super::parser::Expr;
use super::origin::{Branch, for_each_argument_value};
use super::{EvalCtx, evaluate_expression, to_bool};

/// Scalar logical tests accept TRUE and FALSE as text. Other text is
/// invalid. A spreadsheet error remains an error in the enclosing formula.
pub(super) fn logical(value: CellValue) -> std::result::Result<bool, CellValue> {
    match value {
        CellValue::Error(_) => Err(value),
        CellValue::String(s) if s.eq_ignore_ascii_case("TRUE") => Ok(true),
        CellValue::String(s) if s.eq_ignore_ascii_case("FALSE") => Ok(false),
        CellValue::String(_) => Err(CellValue::Error("#VALUE!".to_owned())),
        other => Ok(to_bool(&other)),
    }
}

pub(crate) fn eval_if(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if_branch(ctx, current_sheet, args)?.evaluate(ctx, current_sheet)
}

/// The argument IF selects, so a caller can tell whether it is a reference.
pub(crate) fn if_branch<'a>(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &'a [Expr],
) -> Result<Branch<'a>> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(Branch::Value(CellValue::Error(
            "IF expects 2 or 3 arguments".to_string(),
        )));
    }

    let cond_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let cond = match logical(cond_val) {
        Ok(cond) => cond,
        Err(error) => return Ok(Branch::Value(error)),
    };

    Ok(if cond {
        Branch::Expr(&args[1])
    } else if let Some(otherwise) = args.get(2) {
        Branch::Expr(otherwise)
    } else {
        Branch::Value(CellValue::Bool(false))
    })
}

pub(crate) fn eval_ifs(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    ifs_branch(ctx, current_sheet, args)?.evaluate(ctx, current_sheet)
}

/// The result IFS selects: the value paired with the first true condition.
pub(crate) fn ifs_branch<'a>(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &'a [Expr],
) -> Result<Branch<'a>> {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return Ok(Branch::Value(CellValue::Error(
            "IFS expects an even number of arguments (condition/result pairs)".to_string(),
        )));
    }
    for pair in args.chunks(2) {
        let condition = evaluate_expression(ctx, current_sheet, &pair[0])?;
        match logical(condition) {
            Ok(true) => return Ok(Branch::Expr(&pair[1])),
            Ok(false) => {},
            Err(error) => return Ok(Branch::Value(error)),
        }
    }
    Ok(Branch::Value(CellValue::Error("#N/A".to_string())))
}

/// Logical aggregates ignore text and blanks in referenced cells. Keep
/// looking for errors even after a boolean alone would decide the result.
fn logical_aggregate(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    mut result: bool,
    combine: fn(bool, bool) -> bool,
) -> Result<CellValue> {
    let mut seen = false;
    for arg in args {
        let mut error = None;
        for_each_argument_value(ctx, current_sheet, arg, |value, from_reference| {
            let direct = !from_reference;
            let input = match value {
                CellValue::Error(_) => {
                    error.get_or_insert_with(|| value.clone());
                    return Ok(());
                },
                CellValue::String(s) if direct && s.eq_ignore_ascii_case("TRUE") => true,
                CellValue::String(s) if direct && s.eq_ignore_ascii_case("FALSE") => false,
                CellValue::Empty | CellValue::String(_) => return Ok(()),
                _ => to_bool(value),
            };
            seen = true;
            result = combine(result, input);
            Ok(())
        })?;
        if let Some(error) = error {
            return Ok(error);
        }
    }
    if !seen && !args.is_empty() {
        return Ok(CellValue::Error("#VALUE!".to_owned()));
    }
    Ok(CellValue::Bool(result))
}

pub(crate) fn eval_and(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    logical_aggregate(ctx, current_sheet, args, true, |a, b| a && b)
}

pub(crate) fn eval_or(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    logical_aggregate(ctx, current_sheet, args, false, |a, b| a || b)
}

pub(crate) fn eval_xor(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.is_empty() {
        return Ok(CellValue::Error(
            "XOR expects at least 1 argument".to_string(),
        ));
    }
    logical_aggregate(ctx, current_sheet, args, false, |a, b| a ^ b)
}

pub(crate) fn eval_not(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("NOT expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    Ok(match logical(v) {
        Ok(value) => CellValue::Bool(!value),
        Err(error) => error,
    })
}

pub(crate) fn eval_true(_: EvalCtx<'_>, _: &str, args: &[Expr]) -> Result<CellValue> {
    if !args.is_empty() {
        return Ok(CellValue::Error("TRUE expects no arguments".to_string()));
    }
    Ok(CellValue::Bool(true))
}

pub(crate) fn eval_false(_: EvalCtx<'_>, _: &str, args: &[Expr]) -> Result<CellValue> {
    if !args.is_empty() {
        return Ok(CellValue::Error("FALSE expects no arguments".to_string()));
    }
    Ok(CellValue::Bool(false))
}

pub(crate) fn eval_switch(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    switch_branch(ctx, current_sheet, args)?.evaluate(ctx, current_sheet)
}

/// The result SWITCH selects: the first matching case or the default.
pub(crate) fn switch_branch<'a>(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &'a [Expr],
) -> Result<Branch<'a>> {
    if args.len() < 3 {
        return Ok(Branch::Value(CellValue::Error(
            "SWITCH expects at least 3 arguments (expression, value1, result1, ...)".to_string(),
        )));
    }

    let target = evaluate_expression(ctx, current_sheet, &args[0])?;
    if let CellValue::Error(_) = target {
        return Ok(Branch::Value(target));
    }

    let mut i = 1;
    while i + 1 < args.len() {
        let val = evaluate_expression(ctx, current_sheet, &args[i])?;
        if val == target {
            return Ok(Branch::Expr(&args[i + 1]));
        }
        i += 2;
    }

    // Default value if exists (odd number of arguments total)
    Ok(if args.len().is_multiple_of(2) {
        Branch::Expr(&args[args.len() - 1])
    } else {
        Branch::Value(CellValue::Error("#N/A".to_string()))
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::Expr;

    #[test]
    fn direct_text_that_is_not_logical_is_skipped() {
        use crate::parser::parse_expression;
        let engine = crate::engine::test_helpers::TestEngine::new();
        for (formula, expected) in [
            (r#"AND("1",1)"#, CellValue::Bool(true)),
            (r#"OR("TRUE",0)"#, CellValue::Bool(true)),
            (r#"AND("1")"#, CellValue::Error("#VALUE!".into())),
        ] {
            let expr = parse_expression("Sheet1", formula).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{formula}"
            );
        }
    }

    fn bool_expr(b: bool) -> Expr {
        Expr::Literal(CellValue::Bool(b))
    }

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
    fn test_eval_if_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), num_expr(1.0), num_expr(0.0)];
        let result = eval_if(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1),
            _ => panic!("Expected Int(1)"),
        }
    }

    #[test]
    fn test_eval_if_false() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(false), num_expr(1.0), num_expr(0.0)];
        let result = eval_if(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 0),
            _ => panic!("Expected Int(0)"),
        }
    }

    #[test]
    fn test_eval_if_no_else() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(false), num_expr(1.0)];
        let result = eval_if(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn if_requires_a_logical_condition_and_evaluates_only_one_branch() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        for (text, expected) in [
            ("IF(1/0,1,2)", CellValue::Error("#DIV/0!".to_owned())),
            (r#"IF("fAlSe",1/0,FALSE)"#, CellValue::Bool(false)),
            (r#"IF("TRUE",TRUE,1/0)"#, CellValue::Bool(true)),
            (r#"IF("other",1,2)"#, CellValue::Error("#VALUE!".to_owned())),
        ] {
            let expr = crate::parser::parse_expression("Sheet1", text).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{text}"
            );
        }
    }

    #[test]
    fn test_eval_if_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true)];
        let result = eval_if(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2 or 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_ifs_first_match() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            bool_expr(true),
            num_expr(1.0),
            bool_expr(false),
            num_expr(2.0),
        ];
        let result = eval_ifs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 1),
            _ => panic!("Expected Int(1)"),
        }
    }

    #[test]
    fn test_eval_ifs_second_match() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            bool_expr(false),
            num_expr(1.0),
            bool_expr(true),
            num_expr(2.0),
        ];
        let result = eval_ifs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 2),
            _ => panic!("Expected Int(2)"),
        }
    }

    #[test]
    fn test_eval_ifs_no_match() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            bool_expr(false),
            num_expr(1.0),
            bool_expr(false),
            num_expr(2.0),
        ];
        let result = eval_ifs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert_eq!(e, "#N/A"),
            _ => panic!("Expected #N/A error"),
        }
    }

    #[test]
    fn test_eval_ifs_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true)];
        let result = eval_ifs(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("even number")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn logical_functions_check_all_inputs_and_retain_errors() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let error = CellValue::Error("#DIV/0!".into());
        let single = Expr::Literal(error.clone());
        let arg = std::slice::from_ref(&single);
        assert_eq!(eval_not(ctx, "Sheet1", arg).unwrap(), error);
        for function in [eval_and, eval_or, eval_xor] {
            let args = [bool_expr(false), bool_expr(true), single.clone()];
            assert_eq!(function(ctx, "Sheet1", &args).unwrap(), error);
            assert_eq!(
                function(ctx, "Sheet1", &[str_expr("x")]).unwrap(),
                CellValue::Error("#VALUE!".into())
            );
        }
        assert_eq!(
            eval_not(ctx, "Sheet1", &[str_expr("false")]).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            eval_ifs(
                ctx,
                "Sheet1",
                &[
                    str_expr("FALSE"),
                    num_expr(1.0),
                    bool_expr(true),
                    num_expr(2.0)
                ]
            )
            .unwrap(),
            CellValue::Int(2)
        );
    }

    #[test]
    fn test_eval_and_empty() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_and(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_and_all_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), bool_expr(true), bool_expr(true)];
        let result = eval_and(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_and_one_false() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), bool_expr(false), bool_expr(true)];
        let result = eval_and(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_and_numeric_truthy() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0), num_expr(2.0)];
        let result = eval_and(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_and_numeric_falsy() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0), num_expr(0.0)];
        let result = eval_and(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_or_empty() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_or(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_or_one_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(false), bool_expr(true), bool_expr(false)];
        let result = eval_or(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_or_all_false() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(false), bool_expr(false), bool_expr(false)];
        let result = eval_or(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_or_numeric() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.0), num_expr(1.0)];
        let result = eval_or(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_xor_empty() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_xor(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects at least 1")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_xor_one_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true)];
        let result = eval_xor(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_xor_two_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), bool_expr(true)];
        let result = eval_xor(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_xor_three_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), bool_expr(true), bool_expr(true)];
        let result = eval_xor(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_xor_mixed() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true), bool_expr(false), bool_expr(true)];
        let result = eval_xor(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_not_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(true)];
        let result = eval_not(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_not_false() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![bool_expr(false)];
        let result = eval_not(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_not_zero() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.0)];
        let result = eval_not(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_not_nonzero() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0)];
        let result = eval_not(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_not_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![];
        let result = eval_not(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 argument")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_true() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_true(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_true_with_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0)];
        let result = eval_true(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects no arguments")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_false() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_false(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_false_with_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0)];
        let result = eval_false(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects no arguments")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_switch_match_first() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            num_expr(1.0),
            num_expr(1.0),
            str_expr("one"),
            num_expr(2.0),
            str_expr("two"),
        ];
        let result = eval_switch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "one"),
            _ => panic!("Expected String('one')"),
        }
    }

    #[test]
    fn test_eval_switch_match_second() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            num_expr(2.0),
            num_expr(1.0),
            str_expr("one"),
            num_expr(2.0),
            str_expr("two"),
        ];
        let result = eval_switch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "two"),
            _ => panic!("Expected String('two')"),
        }
    }

    #[test]
    fn test_eval_switch_no_match() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            num_expr(3.0),
            num_expr(1.0),
            str_expr("one"),
            num_expr(2.0),
            str_expr("two"),
        ];
        let result = eval_switch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert_eq!(e, "#N/A"),
            _ => panic!("Expected #N/A error"),
        }
    }

    #[test]
    fn test_eval_switch_default() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            num_expr(3.0),
            num_expr(1.0),
            str_expr("one"),
            num_expr(2.0),
            str_expr("two"),
            str_expr("default"),
        ];
        let result = eval_switch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "default"),
            _ => panic!("Expected String('default')"),
        }
    }

    #[test]
    fn test_eval_switch_too_few_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0), num_expr(1.0)];
        let result = eval_switch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("at least 3")),
            _ => panic!("Expected Error"),
        }
    }
}
