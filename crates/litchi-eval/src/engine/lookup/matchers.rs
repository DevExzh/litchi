use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::{EvalCtx, evaluate_expression, flatten_range_expr, to_number};
use super::helpers::{
    Mode, find_exact_match_index, is_1d, mode_argument, not_available, value_error, values_equal,
};

pub(crate) fn eval_match(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(CellValue::Error(
            "MATCH expects 2 or 3 arguments (lookup_value, lookup_array, [match_type])".to_string(),
        ));
    }

    let lookup_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    if let CellValue::Error(_) = lookup_val {
        return Ok(lookup_val);
    }
    let lookup_array = flatten_range_expr(ctx, current_sheet, &args[1])?;

    if !is_1d(&lookup_array) {
        return Ok(CellValue::Error(
            "MATCH lookup_array must be a one-dimensional range".to_string(),
        ));
    }

    let match_type = if args.len() == 3 {
        let mt_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        match to_number(&mt_val) {
            Some(0.0) => 0,
            _ => {
                return Ok(CellValue::Error(
                    "MATCH currently only supports match_type = 0 (exact match)".to_string(),
                ));
            },
        }
    } else {
        0
    };

    if match_type != 0 {
        return Ok(CellValue::Error(
            "MATCH currently only supports exact match (match_type = 0)".to_string(),
        ));
    }

    if let Some(idx) = find_exact_match_index(&lookup_val, &lookup_array.values) {
        Ok(CellValue::Int((idx + 1) as i64))
    } else {
        Ok(not_available())
    }
}

pub(crate) fn eval_xmatch(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 4 {
        return Ok(CellValue::Error(
            "XMATCH expects 2 to 4 arguments (lookup_value, lookup_array, [match_mode], [search_mode])"
                .to_string(),
        ));
    }

    let lookup_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    if let CellValue::Error(_) = lookup_val {
        return Ok(lookup_val);
    }
    let lookup_array = flatten_range_expr(ctx, current_sheet, &args[1])?;

    if !is_1d(&lookup_array) {
        return Ok(value_error());
    }

    let reverse = match exact_match_modes(ctx, current_sheet, "XMATCH", args.get(2), args.get(3))? {
        Ok(reverse) => reverse,
        Err(result) => return Ok(result),
    };

    match find_match(&lookup_val, &lookup_array.values, reverse) {
        Some(idx) => Ok(CellValue::Int((idx + 1) as i64)),
        None => Ok(not_available()),
    }
}

/// Reads the `match_mode` and `search_mode` arguments of XLOOKUP or XMATCH.
/// Returns whether to search from the last item, or the value the function
/// returns instead: `#VALUE!` for a mode the function does not define, the
/// argument's own error, or a message for a defined mode this evaluator does
/// not implement.
pub(super) fn exact_match_modes(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    function: &str,
    match_mode: Option<&Expr>,
    search_mode: Option<&Expr>,
) -> Result<std::result::Result<bool, CellValue>> {
    match mode_argument(ctx, current_sheet, match_mode, 0, &[-1, 0, 1, 2])? {
        Mode::Valid(0) => {},
        Mode::Valid(_) => {
            return Ok(Err(CellValue::Error(format!(
                "{function} currently only supports match_mode = 0 (exact match)"
            ))));
        },
        Mode::Invalid(result) => return Ok(Err(result)),
    }
    match mode_argument(ctx, current_sheet, search_mode, 1, &[1, -1, 2, -2])? {
        Mode::Valid(1) => Ok(Ok(false)),
        Mode::Valid(-1) => Ok(Ok(true)),
        Mode::Valid(_) => Ok(Err(CellValue::Error(format!(
            "{function} currently only supports search_mode = 1 or -1"
        )))),
        Mode::Invalid(result) => Ok(Err(result)),
    }
}

/// The index of the first item equal to `lookup_val`, or of the last one
/// when `reverse` is set.
pub(super) fn find_match(
    lookup_val: &CellValue,
    values: &[CellValue],
    reverse: bool,
) -> Option<usize> {
    if reverse {
        values.iter().rposition(|v| values_equal(lookup_val, v))
    } else {
        find_exact_match_index(lookup_val, values)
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
    fn test_eval_match_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        // Set up a lookup array [10, 20, 30, 40, 50]
        let values = vec![
            CellValue::Int(10),
            CellValue::Int(20),
            CellValue::Int(30),
            CellValue::Int(40),
            CellValue::Int(50),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 5, values);

        // MATCH(30, Sheet1!A1:E1) should return 3
        let args = vec![num_expr(30.0), range_expr("Sheet1", 1, 1, 1, 5)];
        let result = eval_match(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(3));
    }

    #[test]
    fn test_eval_match_string() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::String("apple".to_string()),
            CellValue::String("banana".to_string()),
            CellValue::String("cherry".to_string()),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 3, values);

        // MATCH("banana", Sheet1!A1:C1) should return 2
        let args = vec![str_expr("banana"), range_expr("Sheet1", 1, 1, 1, 3)];
        let result = eval_match(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(2));
    }

    #[test]
    fn test_eval_match_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![CellValue::Int(1), CellValue::Int(2), CellValue::Int(3)];
        engine.add_range("Sheet1", 1, 1, 1, 3, values);

        let args = vec![num_expr(99.0), range_expr("Sheet1", 1, 1, 1, 3)];
        let result = eval_match(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn test_eval_match_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let args = vec![num_expr(1.0)];
        let result = eval_match(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2 or 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_xmatch_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::Int(100),
            CellValue::Int(200),
            CellValue::Int(300),
        ];
        engine.add_range("Sheet1", 1, 1, 1, 3, values);

        // XMATCH(200, Sheet1!A1:C1) should return 2
        let args = vec![num_expr(200.0), range_expr("Sheet1", 1, 1, 1, 3)];
        let result = eval_xmatch(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(2));
    }

    #[test]
    fn test_eval_xmatch_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![CellValue::Int(1), CellValue::Int(2)];
        engine.add_range("Sheet1", 1, 1, 1, 2, values);

        let args = vec![num_expr(999.0), range_expr("Sheet1", 1, 1, 1, 2)];
        let result = eval_xmatch(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn test_eval_xmatch_wrong_args() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let args = vec![num_expr(1.0)];
        let result = eval_xmatch(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2 to 4")),
            _ => panic!("Expected Error"),
        }
    }
}
