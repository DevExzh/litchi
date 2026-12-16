use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::super::EvalCtx;

pub(crate) fn eval_min(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    extremum(ctx, current_sheet, args, false, f64::min)
}

pub(crate) fn eval_max(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    extremum(ctx, current_sheet, args, false, f64::max)
}

pub(crate) fn eval_mina(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    extremum(ctx, current_sheet, args, true, f64::min)
}

pub(crate) fn eval_maxa(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    extremum(ctx, current_sheet, args, true, f64::max)
}

fn extremum(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    include_text_and_logical: bool,
    select: fn(f64, f64) -> f64,
) -> Result<CellValue> {
    let mut result = None;
    let error =
        super::sum::aggregate_numbers(ctx, current_sheet, args, include_text_and_logical, |n| {
            result = Some(result.map_or(n, |current| select(current, n)));
        })?;
    Ok(error.unwrap_or(CellValue::Float(result.unwrap_or(0.0))))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::engine::test_helpers::TestEngine;
    use crate::parser::Expr;

    #[test]
    fn test_eval_min_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(10));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(5));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(20));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_min(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 5.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_min_empty() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_min(ctx, "Sheet1", &args).unwrap();
        // MIN returns 0 when no numeric values found
        match result {
            CellValue::Float(v) => assert!(v.abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_max_basic() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Int(10));
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(5));
        engine.set_cell("Sheet1", 2, 0, CellValue::Int(20));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_max(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 20.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_mina_includes_bool() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Bool(true)); // 1.0
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(0));
        engine.set_cell("Sheet1", 2, 0, CellValue::String("text".to_string())); // 0.0
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_mina(ctx, "Sheet1", &args).unwrap();
        // MINA includes text as 0, bool as 0/1 - min should be 0
        match result {
            CellValue::Float(v) => assert!(v.abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }

    #[test]
    fn test_eval_maxa_includes_bool() {
        let engine = TestEngine::new();
        let ctx = engine.ctx();
        engine.set_cell("Sheet1", 0, 0, CellValue::Bool(true)); // 1.0
        engine.set_cell("Sheet1", 1, 0, CellValue::Int(0));
        engine.set_cell("Sheet1", 2, 0, CellValue::String("text".to_string())); // 0.0
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 2,
            end_col: 0,
        });
        let args = vec![range];
        let result = eval_maxa(ctx, "Sheet1", &args).unwrap();
        // MAXA includes text as 0, bool as 0/1 - max should be 1
        match result {
            CellValue::Float(v) => assert!((v - 1.0).abs() < 1e-9),
            _ => panic!("Expected Float, got {:?}", result),
        }
    }
}
