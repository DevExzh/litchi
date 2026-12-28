use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::bin_op::arithmetic;
use super::super::logical::logical;
use super::super::{EvalCtx, evaluate_expression};
use super::helpers::{
    exact_matcher, flatten_lookup_array, legacy_key, name_error, not_available, value_error,
};
use super::vector::approximate_match;

enum Direction {
    Vertical,
    Horizontal,
}

pub(crate) fn eval_vlookup(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 4 {
        return Ok(CellValue::Error(
            "VLOOKUP expects 3 or 4 arguments (lookup_value, table_array, col_index_num, [range_lookup])"
                .to_string(),
        ));
    }

    table_lookup(ctx, current_sheet, args, Direction::Vertical)
}

pub(crate) fn eval_hlookup(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 4 {
        return Ok(CellValue::Error(
            "HLOOKUP expects 3 or 4 arguments (lookup_value, table_array, row_index_num, [range_lookup])"
                .to_string(),
        ));
    }

    table_lookup(ctx, current_sheet, args, Direction::Horizontal)
}

fn table_lookup(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    direction: Direction,
) -> Result<CellValue> {
    let lookup_val = legacy_key(evaluate_expression(ctx, current_sheet, &args[0])?);
    let Some(table) = flatten_lookup_array(ctx, current_sheet, &args[1])? else {
        return Ok(name_error());
    };

    if let CellValue::Error(_) = lookup_val {
        return Ok(lookup_val);
    }
    let (index, referenced) =
        super::super::origin::evaluate_with_origin(ctx, current_sheet, &args[2])?;
    let index = match arithmetic(&index, ctx.into())? {
        Some(n) if n.is_finite() => n as usize,
        // An unusable index cell is an invalid reference. An error
        // raised by the index expression itself propagates immediately.
        _ if matches!(index, CellValue::Error(_)) && !referenced => return Ok(index),
        _ if referenced => usize::MAX,
        _ => return Ok(value_error()),
    };

    let approximate = if let Some(mode) = args.get(3) {
        let mode = evaluate_expression(ctx, current_sheet, mode)?;
        match arithmetic(&mode, ctx.into())? {
            Some(n) => n != 0.0,
            None => match logical(mode) {
                Ok(flag) => flag,
                Err(error) => return Ok(error),
            },
        }
    } else {
        true
    };

    let (keys, stride, limit, result_stride) = match direction {
        Direction::Vertical => (&table.values[..], table.cols, table.cols, 1),
        Direction::Horizontal => (&table.values[..table.cols], 1, table.rows, table.cols),
    };
    let position = if approximate {
        approximate_match(&lookup_val, keys, stride, false)
    } else {
        keys.iter()
            .step_by(stride)
            .position(exact_matcher(&lookup_val, true))
    };
    // Excel checks the numeric index only after finding a key.
    let Some(pos) = position else {
        return Ok(not_available());
    };
    if index == 0 {
        return Ok(value_error());
    }
    if index > limit {
        return Ok(CellValue::Error("#REF!".into()));
    }
    Ok(table.values[pos * stride + (index - 1) * result_stride].clone())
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
    fn test_vlookup_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        // Create a table: | ID | Name  | Value |
        //                   | 1  | Alice | 100   |
        //                   | 2  | Bob   | 200   |
        //                   | 3  | Carol | 300   |
        let values = vec![
            CellValue::Int(1),
            CellValue::String("Alice".to_string()),
            CellValue::Int(100),
            CellValue::Int(2),
            CellValue::String("Bob".to_string()),
            CellValue::Int(200),
            CellValue::Int(3),
            CellValue::String("Carol".to_string()),
            CellValue::Int(300),
        ];
        engine.add_range("Sheet1", 1, 1, 3, 3, values);

        // VLOOKUP(2, Sheet1!A1:C3, 2) should return "Bob"
        let args = vec![
            num_expr(2.0),
            range_expr("Sheet1", 1, 1, 3, 3),
            num_expr(2.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::String("Bob".to_string()));
    }

    #[test]
    fn test_vlookup_third_column() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::Int(1),
            CellValue::String("Alice".to_string()),
            CellValue::Int(100),
            CellValue::Int(2),
            CellValue::String("Bob".to_string()),
            CellValue::Int(200),
        ];
        engine.add_range("Sheet1", 1, 1, 2, 3, values);

        // VLOOKUP(2, Sheet1!A1:C2, 3) should return 200
        let args = vec![
            num_expr(2.0),
            range_expr("Sheet1", 1, 1, 2, 3),
            num_expr(3.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(200));
    }

    #[test]
    fn test_vlookup_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::Int(1),
            CellValue::String("Alice".to_string()),
            CellValue::Int(2),
            CellValue::String("Bob".to_string()),
        ];
        engine.add_range("Sheet1", 1, 1, 2, 2, values);

        let args = vec![
            num_expr(999.0),
            range_expr("Sheet1", 1, 1, 2, 2),
            num_expr(2.0),
            num_expr(0.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn test_vlookup_col_index_out_of_bounds() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![CellValue::Int(1), CellValue::String("Alice".to_string())];
        engine.add_range("Sheet1", 1, 1, 1, 2, values);

        let args = vec![
            num_expr(1.0),
            range_expr("Sheet1", 1, 1, 1, 2),
            num_expr(5.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#REF!".into()));
        let missing = [
            num_expr(0.0),
            range_expr("Sheet1", 1, 1, 1, 2),
            num_expr(5.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &missing).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".into()));
    }

    #[test]
    fn test_vlookup_string_lookup() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::String("apple".to_string()),
            CellValue::Int(100),
            CellValue::String("banana".to_string()),
            CellValue::Int(200),
        ];
        engine.add_range("Sheet1", 1, 1, 2, 2, values);

        // VLOOKUP("banana", Sheet1!A1:B2, 2) should return 200
        let args = vec![
            str_expr("banana"),
            range_expr("Sheet1", 1, 1, 2, 2),
            num_expr(2.0),
        ];
        let result = eval_vlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(200));
    }

    #[test]
    fn test_hlookup_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        // Create a horizontal table:
        // | Name  | Alice | Bob   | Carol |
        // | Value | 100   | 200   | 300   |
        let values = vec![
            CellValue::String("Name".to_string()),
            CellValue::String("Alice".to_string()),
            CellValue::String("Bob".to_string()),
            CellValue::String("Carol".to_string()),
            CellValue::String("Value".to_string()),
            CellValue::Int(100),
            CellValue::Int(200),
            CellValue::Int(300),
        ];
        engine.add_range("Sheet1", 1, 1, 2, 4, values);

        // HLOOKUP("Bob", Sheet1!A1:D2, 2) should return 200
        let args = vec![
            str_expr("Bob"),
            range_expr("Sheet1", 1, 1, 2, 4),
            num_expr(2.0),
        ];
        let result = eval_hlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Int(200));
    }

    #[test]
    fn test_hlookup_not_found() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![
            CellValue::String("A".to_string()),
            CellValue::String("B".to_string()),
            CellValue::Int(1),
            CellValue::Int(2),
        ];
        engine.add_range("Sheet1", 1, 1, 2, 2, values);

        let args = vec![
            str_expr("Z"),
            range_expr("Sheet1", 1, 1, 2, 2),
            num_expr(2.0),
            num_expr(0.0),
        ];
        let result = eval_hlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn test_hlookup_row_index_out_of_bounds() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();

        let values = vec![CellValue::String("A".to_string()), CellValue::Int(1)];
        engine.add_range("Sheet1", 1, 1, 1, 2, values);

        let args = vec![
            str_expr("A"),
            range_expr("Sheet1", 1, 1, 1, 2),
            num_expr(5.0),
        ];
        let result = eval_hlookup(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#REF!".into()));
    }
}
