//! Runtime evaluation of parsed formula expressions.
//!
//! This module operates on the small expression AST defined in
//! `sheet::eval::parser` and evaluates it against an evaluation engine.
//!
//! The initial implementation is intentionally conservative and supports
//! only scalar arithmetic over numeric literals and single-cell references.

use litchi_core::sheet::{CellValue, Result};

pub(crate) use super::EngineCtx;
use super::parser::{Expr, RangeRef};
pub(crate) use registry::DispatchCtx;

pub(crate) type EvalCtx<'a> = &'a dyn DispatchCtx;

#[derive(Debug, Clone)]
pub(crate) enum ResolvedName {
    Cell { sheet: String, row: u32, col: u32 },
    Range(RangeRef),
}
pub(crate) trait ReferenceResolver {
    fn resolve_name(&self, _current_sheet: &str, _name: &str) -> Result<Option<ResolvedName>> {
        Ok(None)
    }
}

mod aggregate;
mod bin_op;
mod criteria;
mod criteria_aggs;
mod database;
mod date_time;
pub(crate) mod depth;
mod dispatch;
mod engineering;
mod financial;
mod info;
mod logical;
mod lookup;
mod math;
mod origin;
mod registry;
#[cfg(test)]
mod results;
mod statistical;
mod text;
mod web;
#[cfg(feature = "web_functions")]
pub(crate) use web::MAX_RESPONSE_BYTES;

#[cfg(test)]
pub(crate) mod test_helpers {
    use super::*;
    #[cfg(feature = "web_functions")]
    use crate::Fetch;
    use std::collections::HashMap;
    use std::sync::{Arc, RwLock};

    type TestCellMap = HashMap<(String, u32, u32), CellValue>;

    /// A simple test engine for creating EvalCtx in tests.
    pub(crate) struct TestEngine {
        cells: Arc<RwLock<TestCellMap>>,
        current_pos: Arc<RwLock<Option<(String, u32, u32)>>>,
        sheet_count: usize,
        date1904: bool,
        pub(crate) country: Option<u16>,
        #[cfg(feature = "web_functions")]
        fetch: Option<Arc<dyn Fetch>>,
    }

    impl TestEngine {
        pub(crate) fn new() -> Self {
            Self {
                cells: Arc::new(RwLock::new(HashMap::new())),
                current_pos: Arc::new(RwLock::new(None)),
                sheet_count: 1,
                date1904: false,
                country: None,
                #[cfg(feature = "web_functions")]
                fetch: None,
            }
        }

        pub(crate) fn with_date_system(mut self, date1904: bool) -> Self {
            self.date1904 = date1904;
            self
        }

        #[cfg(feature = "web_functions")]
        pub(crate) fn with_fetch(mut self, fetch: Arc<dyn Fetch>) -> Self {
            self.fetch = Some(fetch);
            self
        }

        /// Returns a reference to self as an EvalCtx
        pub(crate) fn ctx(&self) -> EvalCtx<'_> {
            self
        }

        /// Set a cell value in the test engine
        pub(crate) fn set_cell(&self, sheet: &str, row: u32, col: u32, value: CellValue) {
            let mut cells = self.cells.write().unwrap();
            cells.insert((sheet.to_string(), row, col), value);
        }

        /// Add a range of values starting at the given position
        pub(crate) fn add_range(
            &self,
            sheet: &str,
            start_row: u32,
            start_col: u32,
            rows: usize,
            cols: usize,
            values: Vec<CellValue>,
        ) {
            let mut cells = self.cells.write().unwrap();
            for (idx, value) in values.iter().enumerate() {
                let r = idx / cols;
                let c = idx % cols;
                if r < rows {
                    cells.insert(
                        (
                            sheet.to_string(),
                            start_row + r as u32,
                            start_col + c as u32,
                        ),
                        value.clone(),
                    );
                }
            }
        }

        /// Set the current position for ROW/COLUMN functions
        pub(crate) fn set_current_position(&self, sheet: &str, row: u32, col: u32) {
            let mut pos = self.current_pos.write().unwrap();
            *pos = Some((sheet.to_string(), row, col));
        }
    }

    impl EngineCtx for TestEngine {
        fn get_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
            let cells = self.cells.read().unwrap();
            Ok(cells
                .get(&(sheet_name.to_string(), row, col))
                .cloned()
                .unwrap_or(CellValue::Empty))
        }

        fn current_position(&self) -> Option<(String, u32, u32)> {
            self.current_pos.read().unwrap().clone()
        }

        fn raw_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
            self.get_cell_value(sheet_name, row, col)
        }

        fn current_country_code(&self) -> Option<u16> {
            self.country
        }

        fn is_1904_date_system(&self) -> bool {
            self.date1904
        }

        /// The test transports complete at once: poll the response here.
        #[cfg(feature = "web_functions")]
        fn fetched(&self, url: &str) -> crate::Fetched {
            let Some(fetch) = self.fetch.as_deref() else {
                return crate::Fetched::NoTransport;
            };
            let mut future = fetch.get(url, MAX_RESPONSE_BYTES);
            let mut context = std::task::Context::from_waker(std::task::Waker::noop());
            match future.as_mut().poll(&mut context) {
                std::task::Poll::Ready(response) => crate::Fetched::Body(response.ok()),
                std::task::Poll::Pending => panic!("test transports complete at once"),
            }
        }

        fn get_sheet_index(&self, _name: &str) -> Option<usize> {
            Some(0)
        }

        fn get_sheet_count(&self) -> usize {
            self.sheet_count
        }
    }

    impl ReferenceResolver for TestEngine {}
}

/// Legacy scalar functions take the one value in a range that shares the
/// formula's row or column. An ambiguous intersection yields #VALUE!.
/// An array formula must see the full range or remain unsupported.
pub(crate) fn evaluate_intersection(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    arg: &Expr,
) -> Result<CellValue> {
    match arg {
        Expr::Range(range) => intersect(ctx, range),
        Expr::Name(name) => match ctx.resolve_name(current_sheet, name)? {
            Some(ResolvedName::Range(range)) => intersect(ctx, &range),
            Some(ResolvedName::Cell { sheet, row, col }) => ctx.get_cell_value(&sheet, row, col),
            None => Ok(CellValue::Error("#NAME?".into())),
        },
        _ => evaluate_expression(ctx, current_sheet, arg),
    }
}

fn intersect(ctx: EvalCtx<'_>, range: &RangeRef) -> Result<CellValue> {
    let row = range.start_row;
    let col = range.start_col;
    if row == range.end_row && col == range.end_col {
        return ctx.get_cell_value(&range.sheet, row, col);
    }
    if ctx.in_array_formula() {
        return Err(crate::UNSUPPORTED_FORMULA);
    }
    if let Some((_, r, c)) = ctx.current_position() {
        if row == range.end_row && (col.min(range.end_col)..=col.max(range.end_col)).contains(&c) {
            return ctx.get_cell_value(&range.sheet, row, c);
        }
        if col == range.end_col && (row.min(range.end_row)..=row.max(range.end_row)).contains(&r) {
            return ctx.get_cell_value(&range.sheet, r, col);
        }
    }
    Ok(CellValue::Error("#VALUE!".into()))
}

/// Fill the supplied slots in order. Some Excel functions convert
/// numbers stored as text but reject logical arguments.
fn fill_numeric_inputs(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    values: &mut [f64],
    allow_logical: bool,
) -> Result<Option<CellValue>> {
    for (arg, slot) in args.iter().zip(values) {
        let value = evaluate_intersection(ctx, current_sheet, arg)?;
        if matches!(value, CellValue::Error(_)) {
            return Ok(Some(value));
        }
        if !allow_logical && matches!(value, CellValue::Bool(_)) {
            return Ok(Some(CellValue::Error("#VALUE!".into())));
        }
        let Some(n) = bin_op::arithmetic(&value, ctx.into())? else {
            return Ok(Some(CellValue::Error("#VALUE!".into())));
        };
        *slot = n;
    }
    Ok(None)
}

/// Evaluate the scalar arguments of a numeric function once, in order.
/// Callers check arity and supply any nonzero defaults. Omitted trailing
/// arguments default to zero. Errors propagate before computation.
pub(crate) fn numeric_inputs<const N: usize>(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    compute: impl FnOnce([f64; N]) -> CellValue,
) -> Result<CellValue> {
    let mut values = [0.0; N];
    if let Some(error) = fill_numeric_inputs(ctx, current_sheet, args, &mut values, true)? {
        return Ok(error);
    }
    let result = compute(values);
    if matches!(result, CellValue::Float(n) if !n.is_finite()) {
        return Ok(CellValue::Error("#NUM!".into()));
    }
    Ok(result)
}

/// Evaluate a parsed expression in the context of an evaluation engine.
pub(crate) fn evaluate_expression(
    ctx: &dyn DispatchCtx,
    current_sheet: &str,
    mut expr: &Expr,
) -> Result<CellValue> {
    // A long chain of signs or left-associative operations uses one frame.
    // The usual single operator needs no list.
    let mut innermost = None;
    let mut operators = Vec::new();
    while let Expr::UnaryMinus(left) | Expr::Binary { left, .. } = expr {
        operators.extend(innermost.replace(expr));
        expr = left;
    }
    depth::check(|| ctx.chain_length())?;
    let mut value = match expr {
        Expr::Literal(v) => v.clone(),
        Expr::Reference { sheet, row, col } => {
            let sheet_name = sheet.as_str();
            ctx.get_cell_value(sheet_name, *row, *col)?
        },
        Expr::Name(name) => match ctx.resolve_name(current_sheet, name.as_str())? {
            Some(ResolvedName::Cell { sheet, row, col }) => {
                ctx.get_cell_value(sheet.as_str(), row, col)?
            },
            Some(ResolvedName::Range(_)) if ctx.requires_scalar() => {
                return Err(crate::UNSUPPORTED_FORMULA);
            },
            Some(ResolvedName::Range(_range)) => CellValue::Error(format!(
                "Named range '{}' cannot be used as a scalar expression",
                name
            )),
            None => CellValue::Error(format!("Unknown name: {}", name)),
        },
        // Range-aware functions consume their arguments directly. A range
        // here is a scalar operand, as in the addition in SUM(A1:A2+B1:B2).
        Expr::Range(_) if ctx.requires_scalar() => return Err(crate::UNSUPPORTED_FORMULA),
        Expr::Range(_) => {
            // A bare range used as a scalar expression is not supported in this
            // MVP engine. Ranges are currently only meaningful as arguments to
            // aggregate functions like SUM.
            CellValue::Error("Range cannot be used as a scalar expression".to_string())
        },
        Expr::UnaryMinus(_) | Expr::Binary { .. } => unreachable!("operators already queued"),
        Expr::FunctionCall { name, args } => {
            dispatch::eval_function(ctx, current_sheet, name, args)?
        },
    };

    for operator in innermost.into_iter().chain(operators.into_iter().rev()) {
        if let Expr::Binary { op, right, .. } = operator {
            let right = evaluate_expression(ctx, current_sheet, right)?;
            let numbers =
                if matches!(value, CellValue::String(_)) || matches!(right, CellValue::String(_)) {
                    ctx.into()
                } else {
                    Default::default()
                };
            value = bin_op::eval_binary_op(*op, value, right, numbers)?;
        } else {
            value = match value {
                CellValue::Int(i) => CellValue::Int(-i),
                CellValue::Float(f) => CellValue::Float(-f),
                error @ CellValue::Error(_) => error,
                other => CellValue::Error(format!("Unary minus on non-numeric value: {:?}", other)),
            };
        }
    }
    Ok(value)
}

pub(crate) fn to_number(value: &CellValue) -> Option<f64> {
    match value {
        CellValue::Int(i) => Some(*i as f64),
        CellValue::Float(f) => Some(*f),
        CellValue::DateTime(d) => Some(*d),
        _ => None,
    }
}

pub(crate) fn to_bool(value: &CellValue) -> bool {
    match value {
        CellValue::Bool(b) => *b,
        CellValue::Int(i) => *i != 0,
        CellValue::Float(f) | CellValue::DateTime(f) => *f != 0.0,
        CellValue::String(s) => !s.is_empty(),
        CellValue::Empty => false,
        CellValue::Error(_) => false,
        CellValue::Formula { .. } => false,
    }
}

pub(crate) fn to_text(value: &CellValue) -> String {
    match value {
        CellValue::Empty => String::new(),
        CellValue::Bool(true) => "TRUE".to_string(),
        CellValue::Bool(false) => "FALSE".to_string(),
        CellValue::Int(i) => i.to_string(),
        CellValue::Float(f) => f.to_string(),
        CellValue::DateTime(d) => d.to_string(),
        CellValue::String(s) => s.clone(),
        CellValue::Error(e) => e.clone(),
        CellValue::Formula { .. } => "[FORMULA]".to_string(),
    }
}

pub(crate) fn is_blank(value: &CellValue) -> bool {
    match value {
        CellValue::Empty => true,
        CellValue::String(s) => s.is_empty(),
        _ => false,
    }
}

pub(crate) fn for_each_value_in_expr<F>(
    ctx: &dyn DispatchCtx,
    current_sheet: &str,
    expr: &Expr,
    mut f: F,
) -> Result<()>
where
    F: FnMut(&CellValue) -> Result<()>,
{
    match expr {
        Expr::Range(range) => {
            let (sr, er) = if range.start_row <= range.end_row {
                (range.start_row, range.end_row)
            } else {
                (range.end_row, range.start_row)
            };
            let (sc, ec) = if range.start_col <= range.end_col {
                (range.start_col, range.end_col)
            } else {
                (range.end_col, range.start_col)
            };

            for row in sr..=er {
                for col in sc..=ec {
                    let v = ctx.get_cell_value(range.sheet.as_str(), row, col)?;
                    f(&v)?;
                }
            }
        },
        Expr::Name(name) => match ctx.resolve_name(current_sheet, name.as_str())? {
            Some(ResolvedName::Cell { sheet, row, col }) => {
                let v = ctx.get_cell_value(sheet.as_str(), row, col)?;
                f(&v)?;
            },
            Some(ResolvedName::Range(range)) => {
                let (sr, er) = if range.start_row <= range.end_row {
                    (range.start_row, range.end_row)
                } else {
                    (range.end_row, range.start_row)
                };
                let (sc, ec) = if range.start_col <= range.end_col {
                    (range.start_col, range.end_col)
                } else {
                    (range.end_col, range.start_col)
                };

                for row in sr..=er {
                    for col in sc..=ec {
                        let v = ctx.get_cell_value(range.sheet.as_str(), row, col)?;
                        f(&v)?;
                    }
                }
            },
            None => {
                let v = CellValue::Error(format!("Unknown name: {}", name));
                f(&v)?;
            },
        },
        other => {
            let v = evaluate_expression(ctx, current_sheet, other)?;
            f(&v)?;
        },
    }
    Ok(())
}

#[derive(Clone)]
pub(crate) struct FlatRange {
    pub(crate) values: Vec<CellValue>,
    pub(crate) rows: usize,
    pub(crate) cols: usize,
}

pub(crate) fn flatten_range_expr(
    ctx: &dyn DispatchCtx,
    current_sheet: &str,
    expr: &Expr,
) -> Result<FlatRange> {
    match expr {
        Expr::Range(range) => flatten_reference(ctx, range),
        Expr::Name(name) => match ctx.resolve_name(current_sheet, name.as_str())? {
            Some(ResolvedName::Cell { sheet, row, col }) => {
                let v = ctx.get_cell_value(sheet.as_str(), row, col)?;
                Ok(FlatRange {
                    values: vec![v],
                    rows: 1,
                    cols: 1,
                })
            },
            Some(ResolvedName::Range(range)) => flatten_reference(ctx, &range),
            None => {
                let v = CellValue::Error(format!("Unknown name: {}", name));
                Ok(FlatRange {
                    values: vec![v],
                    rows: 1,
                    cols: 1,
                })
            },
        },
        other => {
            let v = evaluate_expression(ctx, current_sheet, other)?;
            Ok(FlatRange {
                values: vec![v],
                rows: 1,
                cols: 1,
            })
        },
    }
}

fn flatten_reference(ctx: EvalCtx<'_>, range: &RangeRef) -> Result<FlatRange> {
    let sr = range.start_row.min(range.end_row);
    let er = range.start_row.max(range.end_row);
    let sc = range.start_col.min(range.end_col);
    let ec = range.start_col.max(range.end_col);
    let rows = (er - sr) as usize;
    let cols = (ec - sc) as usize;
    let rows = rows.checked_add(1).ok_or(crate::UNSUPPORTED_FORMULA)?;
    let cols = cols.checked_add(1).ok_or(crate::UNSUPPORTED_FORMULA)?;
    // The workbook enforces its read budget as we visit cells. A reference
    // can span the entire sheet even when that budget is only a few cells.
    let mut values = Vec::with_capacity(rows.saturating_mul(cols).min(4096));
    for row in sr..=er {
        for col in sc..=ec {
            values.push(ctx.get_cell_value(&range.sheet, row, col)?);
        }
    }
    Ok(FlatRange { values, rows, cols })
}
