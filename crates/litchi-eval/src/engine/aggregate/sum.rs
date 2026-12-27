use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::bin_op::arithmetic;
use super::super::origin::for_each_argument_value;
use super::super::{EvalCtx, flatten_range_expr, to_number};

/// Aggregates coerce numeric text and booleans supplied directly. Text,
/// booleans and blanks in cell references are skipped. Return the first
/// spreadsheet error separately from an evaluation failure.
pub(crate) fn for_each_number(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    visit: impl FnMut(f64),
) -> Result<Option<CellValue>> {
    aggregate_numbers(ctx, current_sheet, args, false, visit)
}

/// The A variants count referenced text as zero and referenced logical
/// values as one or zero. Text supplied directly converts as it does for
/// the arithmetic operators, and unconvertible text yields #VALUE!. A value
/// returned by a function that yields a reference, such as INDEX over a
/// range, counts as referenced.
pub(crate) fn aggregate_numbers(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    include_text_and_logical: bool,
    mut visit: impl FnMut(f64),
) -> Result<Option<CellValue>> {
    let date1904 = ctx.is_1904_date_system();
    for arg in args {
        let mut error = None;
        for_each_argument_value(ctx, current_sheet, arg, |v, from_reference| {
            if error.is_none() {
                let direct = !from_reference;
                let mut value = v;
                while let CellValue::Formula {
                    cached_value: Some(inner),
                    ..
                } = value
                {
                    value = inner;
                }
                match value {
                    CellValue::Error(_) => error = Some(value.clone()),
                    CellValue::Bool(value) if direct || include_text_and_logical => {
                        visit(f64::from(*value))
                    },
                    CellValue::String(_) if direct => match arithmetic(value, date1904)? {
                        Some(n) => visit(n),
                        None => error = Some(CellValue::Error("#VALUE!".to_owned())),
                    },
                    CellValue::String(_) if include_text_and_logical => visit(0.0),
                    _ => {
                        if let Some(value) = to_number(value) {
                            visit(value);
                        }
                    },
                }
            }
            Ok(())
        })?;
        if let Some(error) = error {
            return Ok(Some(error));
        }
    }
    Ok(None)
}

/// SERIESSUM and FVSCHEDULE skip blanks. Numeric text converts only when
/// supplied as a single value, never as part of a multi-cell series.
pub(crate) fn series_numbers(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    arg: &Expr,
    mut visit: impl FnMut(f64),
) -> Result<Option<CellValue>> {
    let mut single = true;
    let mut text = None;
    let mut error = None;
    crate::engine::for_each_value_in_expr(ctx, current_sheet, arg, |value| {
        if error.is_none() {
            match value {
                _ if text.is_some() => error = Some(CellValue::Error("#VALUE!".into())),
                CellValue::Empty => {},
                CellValue::Error(_) => error = Some(value.clone()),
                CellValue::String(_) if single => text = Some(value.clone()),
                _ => match to_number(value) {
                    Some(n) => visit(n),
                    None => error = Some(CellValue::Error("#VALUE!".into())),
                },
            }
        }
        single = false;
        Ok(())
    })?;
    if error.is_none()
        && let Some(value) = text
    {
        match arithmetic(&value, ctx.is_1904_date_system())? {
            Some(n) => visit(n),
            None => error = Some(CellValue::Error("#VALUE!".into())),
        }
    }
    Ok(error)
}

pub(crate) fn eval_sum(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    mut args: &[Expr],
) -> Result<CellValue> {
    // A sum produces a number or an error, both unchanged by a unary SUM.
    while let [Expr::FunctionCall { name, args: inner }] = args
        && name == "SUM"
    {
        args = inner;
    }
    let mut total = 0.0;
    let error = for_each_number(ctx, current_sheet, args, |n| total += n)?;
    Ok(error.unwrap_or(CellValue::Float(total)))
}

pub(crate) fn eval_product(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    let mut product = None;
    let error = for_each_number(ctx, current_sheet, args, |n| {
        product = Some(product.unwrap_or(1.0) * n);
    })?;
    Ok(error.unwrap_or(CellValue::Float(product.unwrap_or(0.0))))
}

pub(crate) fn eval_sumproduct(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() {
        return Ok(CellValue::Error(
            "SUMPRODUCT expects at least 1 argument".to_string(),
        ));
    }

    let mut flattened_args = Vec::with_capacity(args.len());
    for arg in args {
        flattened_args.push(flatten_range_expr(ctx, current_sheet, arg)?);
    }

    if flattened_args
        .iter()
        .any(|a| matches!(a.values.as_slice(), [CellValue::Empty]))
    {
        return Ok(CellValue::Error("#VALUE!".into()));
    }

    // All arrays must have the same dimensions
    let rows = flattened_args[0].rows;
    let cols = flattened_args[0].cols;
    for arg in &flattened_args[1..] {
        if arg.rows != rows || arg.cols != cols {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
    }

    let mut total = 0.0;
    for i in 0..(rows * cols) {
        let mut product = 1.0;
        for arg in &flattened_args {
            let val = &arg.values[i];
            if matches!(val, CellValue::Error(_)) {
                return Ok(val.clone());
            }
            let n = to_number(val).unwrap_or(0.0);
            product *= n;
        }
        total += product;
    }

    Ok(CellValue::Float(total))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::engine::test_helpers::TestEngine;
    use crate::parser::Expr;

    #[test]
    fn aggregates_coerce_direct_values_and_propagate_errors_in_references() {
        use crate::{engine::evaluate_expression, parser::parse_expression};

        let engine = TestEngine::new();
        engine.set_cell("Sheet1", 1, 1, CellValue::Bool(true));
        engine.set_cell("Sheet1", 2, 1, CellValue::String("7".to_owned()));
        engine.set_cell("Sheet1", 3, 1, CellValue::Error("#N/A".to_owned()));
        for (text, expected) in [
            (r#"SUM(TRUE,"7",A1:A2,A1)"#, CellValue::Float(8.0)),
            (r#"SUM("12.5%",1)"#, CellValue::Float(1.125)),
            ("SUM(A1:A3)", CellValue::Error("#N/A".to_owned())),
            ("SUM(1/0)", CellValue::Error("#DIV/0!".to_owned())),
            (r#"PRODUCT("2",3,A1:A2)"#, CellValue::Float(6.0)),
            (r#"AVERAGE("2",TRUE,A1:A2)"#, CellValue::Float(1.5)),
            (r#"MAX("-1",-2,A1:A2)"#, CellValue::Float(-1.0)),
            (r#"MIN("9",10,A1:A2)"#, CellValue::Float(9.0)),
            (r#"SUMSQ("3",TRUE,A1:A2)"#, CellValue::Float(10.0)),
            ("PRODUCT(0,A3)", CellValue::Error("#N/A".to_owned())),
            (
                "SUMPRODUCT(A1:A3,A1:A3)",
                CellValue::Error("#N/A".to_owned()),
            ),
            ("AVERAGE(A1:A3)", CellValue::Error("#N/A".to_owned())),
            ("MIN(A3,0)", CellValue::Error("#N/A".to_owned())),
            ("MAX(0,A3)", CellValue::Error("#N/A".to_owned())),
            ("SUMSQ(A1:A3)", CellValue::Error("#N/A".to_owned())),
            (r#"SUM("none")"#, CellValue::Error("#VALUE!".to_owned())),
        ] {
            let expr = parse_expression("Sheet1", text).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{text}"
            );
        }
    }

    #[test]
    fn values_returned_as_references_are_skipped_like_referenced_cells() {
        use crate::{engine::evaluate_expression, parser::parse_expression};

        let engine = TestEngine::new();
        engine.set_cell("Sheet1", 1, 1, CellValue::Int(10));
        engine.set_cell("Sheet1", 2, 1, CellValue::String("7".to_owned()));
        engine.set_cell("Sheet1", 3, 1, CellValue::Bool(true));
        engine.set_cell("Sheet1", 7, 1, CellValue::String("abc".to_owned()));
        let float = CellValue::Float;
        let value_error = || CellValue::Error("#VALUE!".to_owned());
        for (text, expected) in [
            ("SUM(INDEX(A1:A7,2))", float(0.0)),
            ("SUM(INDEX(A1:A7,3))", float(0.0)),
            ("SUM(INDEX(A1:A7,7))", float(0.0)),
            ("SUM(INDEX(A1:A7,1),5)", float(15.0)),
            ("SUM(CHOOSE(1,A2))", float(0.0)),
            ("SUM(IF(TRUE,A2))", float(0.0)),
            ("SUM(IFS(FALSE,1,TRUE,A2))", float(0.0)),
            ("SUM(SWITCH(1,1,A2))", float(0.0)),
            ("SUM(XLOOKUP(10,A1:A1,A2:A2))", float(0.0)),
            // Without a match XLOOKUP returns `if_not_found` with its own
            // origin: typed text converts, a referenced cell is skipped.
            (r#"SUM(XLOOKUP(99,A1:A1,A2:A2,"5"))"#, float(5.0)),
            (r#"SUM(XLOOKUP(99,A1:A1,A2:A2,IF(TRUE,"7")),1)"#, float(8.0)),
            ("SUM(XLOOKUP(99,A1:A1,A1:A1,A2))", float(0.0)),
            ("SUM(XLOOKUP(99,A1:A1,A1:A1,IF(TRUE,A2)))", float(0.0)),
            (
                "SUM(XLOOKUP(99,A1:A1,A2:A2))",
                CellValue::Error("#N/A".to_owned()),
            ),
            ("AVERAGE(IF(TRUE,A3),2)", float(2.0)),
            ("MAX(CHOOSE(2,1,A7),-1)", float(-1.0)),
            // Values computed by a selecting function stay direct.
            (r#"SUM(IF(TRUE,"7"))"#, float(7.0)),
            (r#"SUM(CHOOSE(1,"abc"))"#, value_error()),
            ("SUM(IF(FALSE,A2))", float(0.0)),
            ("SUM(A1:A7)", float(10.0)),
            ("AND(TRUE,IF(TRUE,A7))", CellValue::Bool(true)),
            ("AND(IF(TRUE,A7))", value_error()),
            (r#"OR(FALSE,"true")"#, CellValue::Bool(true)),
        ] {
            let expr = parse_expression("Sheet1", text).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{text}"
            );
        }
    }

    #[test]
    fn direct_text_converts_like_an_arithmetic_operand() {
        use crate::{engine::evaluate_expression, parser::parse_expression};

        let engine = TestEngine::new();
        for (text, expected) in [
            (r#"SUM("1:30")"#, 0.0625),
            (r#"SUM("2019-01-18")"#, 43483.0),
            (r#"SUM("1,000")"#, 1000.0),
            (r#"SUM("$5")"#, 5.0),
            (r#"SUM("-$1,234.5")"#, -1234.5),
            (r#"SUM("50%")"#, 0.5),
            (r#""50%"+0"#, 0.5),
            (r#""1,000"+1"#, 1001.0),
        ] {
            let expr = parse_expression("Sheet1", text).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                CellValue::Float(expected),
                "{text}"
            );
        }
        for text in [
            r#"SUM("1,00")"#,
            r#"SUM("1,0000")"#,
            r#"SUM(",100")"#,
            r#"SUM("$")"#,
            r#"SUM("5$")"#,
            r#""1,00"+0"#,
        ] {
            let expr = parse_expression("Sheet1", text).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                CellValue::Error("#VALUE!".to_owned()),
                "{text}"
            );
        }
    }

    #[test]
    fn test_eval_sum_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(10));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(20));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(30));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_sum(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 60.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_sum_empty() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_sum(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!(v.abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_product_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(2));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(3));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(4));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_product(ctx, "Sheet1", &args).unwrap();
        // 2 * 3 * 4 = 24
        match result {
            CellValue::Float(v) => assert!((v - 24.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_product_no_numbers() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::String("text".to_string()));
        engine.set_cell("Sheet1", 1, 0, CellValue::Empty);
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 1,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_product(ctx, "Sheet1", &args).unwrap();
        // PRODUCT returns 0 when no numeric values found
        match result {
            CellValue::Float(v) => assert!(v.abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_sumproduct_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        // Array 1: 1, 2, 3
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(1));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(2));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(3));
        // Array 2: 4, 5, 6
        engine.set_cell("Sheet1", 0, 1, CellValue::Int(4));
        engine.set_cell("Sheet1", 1, 1, CellValue::Int(5));
        engine.set_cell("Sheet1", 2, 1, CellValue::Int(6));
        let range1 = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let range2 = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 1,
            end_row: 2,
            end_col: 1,
        });
        let args = vec![range1, range2];
        let result = eval_sumproduct(ctx, "Sheet1", &args).unwrap();
        // 1*4 + 2*5 + 3*6 = 4 + 10 + 18 = 32
        match result {
            CellValue::Float(v) => assert!((v - 32.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_sumproduct_mismatched_dims() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        // Array 1: 1, 2, 3 (3 rows)
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(1));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(2));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(3));
        // Array 2: 4, 5 (2 rows)
        engine.set_cell("Sheet1", 0, 1, CellValue::Int(4));
        engine.set_cell("Sheet1", 1, 1, CellValue::Int(5));
        let range1 = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let range2 = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 1,
            end_row: 1,
            end_col: 1,
        });
        let args = vec![range1, range2];
        let result = eval_sumproduct(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#VALUE!")),
            _ => panic!("Expected Error, got {:?}", result),
        }
    }
}
