use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::{EvalCtx, evaluate_expression};
use super::helpers::{
    Mode, exact_matcher, flatten_lookup_array, is_1d, legacy_key, mode_argument, name_error,
    not_available, value_error,
};
use super::vector::approximate_match;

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

    let lookup_val = legacy_key(evaluate_expression(ctx, current_sheet, &args[0])?);
    let Some(lookup_array) = flatten_lookup_array(ctx, current_sheet, &args[1])? else {
        return Ok(name_error());
    };

    if let CellValue::Error(_) = lookup_val {
        return Ok(lookup_val);
    }
    if !is_1d(&lookup_array) {
        return Ok(not_available());
    }

    let match_type = if let Some(expr) = args.get(2) {
        let (value, referenced) =
            super::super::origin::evaluate_with_origin(ctx, current_sheet, expr)?;
        if matches!(value, CellValue::Error(_)) {
            return Ok(if referenced {
                CellValue::Error("#REF!".into())
            } else {
                value
            });
        }
        let Some(n) = super::super::bin_op::arithmetic(&value, ctx.is_1904_date_system())? else {
            return Ok(value_error());
        };
        (n as i64).signum()
    } else {
        1
    };

    let values = &lookup_array.values;
    let position = if match_type == 0 {
        values.iter().position(exact_matcher(&lookup_val, true))
    } else {
        approximate_match(&lookup_val, values, 1, match_type == -1)
    };
    if let Some(idx) = position {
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
    let Some(lookup_array) = flatten_lookup_array(ctx, current_sheet, &args[1])? else {
        return Ok(name_error());
    };

    if !is_1d(&lookup_array) {
        return Ok(value_error());
    }

    let modes = match exact_match_modes(ctx, current_sheet, "XMATCH", args.get(2), args.get(3))? {
        Ok(modes) => modes,
        Err(result) => return Ok(result),
    };

    if let CellValue::Error(_) = lookup_val {
        return Ok(lookup_val);
    }
    match find_match(&lookup_val, &lookup_array.values, modes) {
        Some(idx) => Ok(CellValue::Int((idx + 1) as i64)),
        None => Ok(not_available()),
    }
}

pub(super) struct MatchModes {
    wildcards: bool,
    reverse: bool,
}

/// Read the matching and search modes of XLOOKUP or XMATCH.
pub(super) fn exact_match_modes(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    function: &str,
    match_mode: Option<&Expr>,
    search_mode: Option<&Expr>,
) -> Result<std::result::Result<MatchModes, CellValue>> {
    let wildcards = match mode_argument(ctx, current_sheet, match_mode, 0, &[-1, 0, 1, 2])? {
        Mode::Valid(0) => false,
        Mode::Valid(2) => true,
        Mode::Valid(_) => {
            return Ok(Err(CellValue::Error(format!(
                "{function} currently only supports match_mode = 0 (exact match) or 2 (wildcard match)"
            ))));
        },
        Mode::Invalid(result) => return Ok(Err(result)),
    };
    match mode_argument(ctx, current_sheet, search_mode, 1, &[1, -1, 2, -2])? {
        Mode::Valid(direction @ (1 | -1)) => Ok(Ok(MatchModes {
            wildcards,
            reverse: direction == -1,
        })),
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
    modes: MatchModes,
) -> Option<usize> {
    let matches = exact_matcher(lookup_val, modes.wildcards);
    if modes.reverse {
        values.iter().rposition(matches)
    } else {
        values.iter().position(matches)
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

        let args = vec![
            num_expr(99.0),
            range_expr("Sheet1", 1, 1, 1, 3),
            num_expr(0.0),
        ];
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
