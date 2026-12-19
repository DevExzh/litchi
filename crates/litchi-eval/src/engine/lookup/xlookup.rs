use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::origin::{Branch, is_reference_syntax};
use super::super::{EvalCtx, evaluate_expression, flatten_range_expr, to_number};
use super::helpers::{find_exact_match_index, is_1d};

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
    let lookup_array = flatten_range_expr(ctx, current_sheet, &args[1])?;
    let return_array = flatten_range_expr(ctx, current_sheet, &args[2])?;

    if !is_1d(&lookup_array) || !is_1d(&return_array) {
        return error("XLOOKUP lookup_array and return_array must be one-dimensional ranges");
    }

    if lookup_array.values.len() != return_array.values.len() {
        return error("XLOOKUP lookup_array and return_array must have the same length");
    }

    if args.len() >= 5 {
        let mm_val = evaluate_expression(ctx, current_sheet, &args[4])?;
        if to_number(&mm_val) != Some(0.0) {
            return error("XLOOKUP currently only supports match_mode = 0 (exact match)");
        }
    }

    if args.len() == 6 {
        return error("XLOOKUP search_mode is not supported in this evaluator");
    }

    if let Some(idx) = find_exact_match_index(&lookup_val, &lookup_array.values) {
        let value = return_array.values[idx].clone();
        Ok((Branch::Value(value), is_reference_syntax(&args[2])))
    } else if let Some(not_found) = args.get(3) {
        Ok((Branch::Expr(not_found), false))
    } else {
        // Excel reports a missing match without `if_not_found` as #N/A, so
        // IFNA, ISNA and IFERROR see the standard error value.
        error("#N/A")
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
