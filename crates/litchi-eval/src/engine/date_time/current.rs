use crate::engine::EvalCtx;
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use jiff::{Timestamp, tz::Offset};

use super::helpers::datetime_to_excel_serial;

fn utc_now() -> Option<jiff::civil::DateTime> {
    // Browser builds must use Jiff's JavaScript clock. On native platforms
    // handle a system clock outside the supported instant range explicitly.
    #[cfg(all(target_arch = "wasm32", target_os = "unknown"))]
    let now = Timestamp::now();
    #[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
    let now = Timestamp::try_from(std::time::SystemTime::now()).ok()?;
    Some(Offset::UTC.to_datetime(now))
}

pub(crate) fn eval_today(
    ctx: EvalCtx<'_>,
    _current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if !args.is_empty() {
        return Ok(CellValue::Error("TODAY expects 0 arguments".to_string()));
    }

    let Some(now) = utc_now().map(|dt| dt.date()) else {
        return Ok(CellValue::Error("#NUM!".into()));
    };
    let serial = datetime_to_excel_serial(now.at(0, 0, 0, 0), ctx.is_1904_date_system());
    Ok(CellValue::DateTime(serial))
}

pub(crate) fn eval_now(ctx: EvalCtx<'_>, _current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if !args.is_empty() {
        return Ok(CellValue::Error("NOW expects 0 arguments".to_string()));
    }

    let Some(now) = utc_now() else {
        return Ok(CellValue::Error("#NUM!".into()));
    };
    let serial = datetime_to_excel_serial(now, ctx.is_1904_date_system());
    Ok(CellValue::DateTime(serial))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::Expr;

    #[test]
    fn test_eval_today() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_today(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::DateTime(v) => {
                // TODAY should return a date serial (integer part only)
                assert!(v > 0.0);
                // Should be a whole number (no time component)
                assert_eq!(v, v.floor());
            },
            _ => panic!("Expected DateTime"),
        }
    }

    #[test]
    fn test_eval_today_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![Expr::Literal(CellValue::Int(1))];
        let result = eval_today(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 0 arguments")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_now() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_now(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::DateTime(v) => {
                // NOW should return a datetime serial with fractional part
                assert!(v > 0.0);
            },
            _ => panic!("Expected DateTime"),
        }
    }

    #[test]
    fn test_eval_now_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![Expr::Literal(CellValue::Int(1))];
        let result = eval_now(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 0 arguments")),
            _ => panic!("Expected Error"),
        }
    }
}
