use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::origin::{Branch, is_reference_syntax};
use super::super::{EvalCtx, evaluate_expression};
use super::helpers::{flatten_lookup_array, not_available, value_error};
use super::matchers::{exact_match_modes, find_match};

pub(crate) fn eval_xlookup(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    let (branch, _) = xlookup_branch(ctx, current_sheet, args)?;
    branch.evaluate(ctx, current_sheet)
}

/// The result XLOOKUP selects, and whether it is a cell of `return_array`.
/// Without a match the result is the `if_not_found` argument, so it keeps
/// that argument's origin rather than the return array's.
pub(crate) fn xlookup_branch<'a>(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &'a [Expr],
) -> Result<(Branch<'a>, bool)> {
    let error = |message: &str| Ok((Branch::Value(CellValue::Error(message.to_string())), false));
    if args.len() < 3 || args.len() > 6 {
        return error(
            "XLOOKUP expects 3 to 6 arguments (lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])",
        );
    }

    let lookup_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let Some(lookup_array) = flatten_lookup_array(ctx, current_sheet, &args[1])? else {
        return error("#NAME?");
    };
    let Some(return_array) = flatten_lookup_array(ctx, current_sheet, &args[2])? else {
        return error("#NAME?");
    };

    // lookup_array must be one column or one row, and return_array must
    // span as many rows or columns; any other shape is #VALUE!.
    let lines_up = (lookup_array.cols == 1 && return_array.rows == lookup_array.rows)
        || (lookup_array.rows == 1 && return_array.cols == lookup_array.cols);
    if !lines_up {
        return Ok((Branch::Value(value_error()), false));
    }
    if return_array.values.len() != lookup_array.values.len() {
        return error("XLOOKUP cannot return more than one cell of return_array");
    }

    let reverse = match exact_match_modes(ctx, current_sheet, "XLOOKUP", args.get(4), args.get(5))?
    {
        Ok(reverse) => reverse,
        Err(result) => return Ok((Branch::Value(result), false)),
    };

    // Once the other arguments are valid, an error lookup_value matches
    // nothing: it gives if_not_found when that is supplied, and is itself
    // the result otherwise.
    if let CellValue::Error(_) = lookup_val {
        return Ok(match args.get(3) {
            Some(not_found) => (Branch::Expr(not_found), false),
            None => (Branch::Value(lookup_val), false),
        });
    }

    if let Some(idx) = find_match(&lookup_val, &lookup_array.values, reverse) {
        let value = return_array.values[idx].clone();
        Ok((Branch::Value(value), is_reference_syntax(&args[2])))
    } else if let Some(not_found) = args.get(3) {
        Ok((Branch::Expr(not_found), false))
    } else {
        // Excel reports a missing match without `if_not_found` as #N/A, so
        // IFNA, ISNA and IFERROR see the standard error value.
        Ok((Branch::Value(not_available()), false))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::engine::test_helpers::TestEngine;
    use crate::parser::Expr;
    use crate::parser::ast::RangeRef;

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

    fn range_expr(sheet: &str, start_row: u32, start_col: u32, end_row: u32, end_col: u32) -> Expr {
        Expr::Range(RangeRef {
            sheet: sheet.to_string(),
            start_row,
            start_col,
            end_row,
            end_col,
        })
    }

    #[test]
    fn test_xlookup_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        // Create lookup array [1, 2, 3] and return array ["A", "B", "C"]
        let lookup_values = vec![CellValue::Int(1), CellValue::Int(2), CellValue::Int(3)];
        let return_values = vec![
            CellValue::String("A".to_string()),
            CellValue::String("B".to_string()),
            CellValue::String("C".to_string()),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 3, lookup_values);
        engine.add_range("Sheet1", 2, 1, 1, 3, return_values);

        // XLOOKUP(2, Sheet1!A1:C1, Sheet1!A2:C2) should return "B"
        let args = vec![
            num_expr(2.0),
            range_expr("Sheet1", 1, 1, 1, 3),
            range_expr("Sheet1", 2, 1, 2, 3),
        ];
        let result = eval_xlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("B".to_string()));
    }

    #[test]
    fn test_xlookup_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let lookup_values = vec![CellValue::Int(1), CellValue::Int(2)];
        let return_values = vec![
            CellValue::String("A".to_string()),
            CellValue::String("B".to_string()),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 2, lookup_values);
        engine.add_range("Sheet1", 2, 1, 1, 2, return_values);

        let args = vec![
            num_expr(99.0),
            range_expr("Sheet1", 1, 1, 1, 2),
            range_expr("Sheet1", 2, 1, 2, 2),
        ];
        let result = eval_xlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn missing_match_is_na_in_enclosing_formulas() {
        use crate::parser::parse_expression;

        let engine = TestEngine::new();
        engine.set_cell("Sheet1", 1, 1, CellValue::Int(1));
        engine.set_cell("Sheet1", 2, 1, CellValue::Int(10));
        let na = || CellValue::Error("#N/A".to_string());
        for (text, expected) in [
            ("XLOOKUP(99,A1:A1,A2:A2)", na()),
            (
                r#"IFNA(XLOOKUP(99,A1:A1,A2:A2),"none")"#,
                CellValue::String("none".into()),
            ),
            (
                r#"IFERROR(XLOOKUP(99,A1:A1,A2:A2),"none")"#,
                CellValue::String("none".into()),
            ),
            ("ISNA(XLOOKUP(99,A1:A1,A2:A2))", CellValue::Bool(true)),
            ("ISERROR(XLOOKUP(99,A1:A1,A2:A2))", CellValue::Bool(true)),
            ("SUM(XLOOKUP(99,A1:A1,A2:A2),1)", na()),
            ("AVERAGE(XLOOKUP(99,A1:A1,A2:A2))", na()),
            ("XLOOKUP(99,A1:A1,A2:A2)+1", na()),
            ("IFNA(XLOOKUP(1,A1:A1,A2:A2),0)", CellValue::Int(10)),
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
    fn test_xlookup_if_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let lookup_values = vec![CellValue::Int(1), CellValue::Int(2)];
        let return_values = vec![
            CellValue::String("A".to_string()),
            CellValue::String("B".to_string()),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 2, lookup_values);
        engine.add_range("Sheet1", 2, 1, 1, 2, return_values);

        // XLOOKUP(99, lookup, return, "Not Found")
        let args = vec![
            num_expr(99.0),
            range_expr("Sheet1", 1, 1, 1, 2),
            range_expr("Sheet1", 2, 1, 2, 2),
            str_expr("Not Found"),
        ];
        let result = eval_xlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("Not Found".to_string()));
    }

    #[test]
    fn test_xlookup_string_lookup() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let lookup_values = vec![
            CellValue::String("apple".to_string()),
            CellValue::String("banana".to_string()),
            CellValue::String("cherry".to_string()),
        ];
        let return_values = vec![
            CellValue::Int(100),
            CellValue::Int(200),
            CellValue::Int(300),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 3, lookup_values);
        engine.add_range("Sheet1", 2, 1, 1, 3, return_values);

        // XLOOKUP("banana", lookup, return) should return 200
        let args = vec![
            str_expr("banana"),
            range_expr("Sheet1", 1, 1, 1, 3),
            range_expr("Sheet1", 2, 1, 2, 3),
        ];
        let result = eval_xlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(200));
    }

    #[test]
    fn test_xlookup_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let args = vec![num_expr(1.0), num_expr(2.0)];
        let result = eval_xlookup(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 to 6")),
            _ => panic!("Expected Error"),
        }
    }
}
