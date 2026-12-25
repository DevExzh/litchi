//! Calculations of many cells that can be attempted twice: a formula that runs
//! out of stack ends the first attempt, and the second one has a larger stack.

use super::{Error, Formula, Grid, LimitKind, Report, Status, Value};
use crate::Result;
use litchi_eval::FormulaEvaluator;

impl Grid<'_> {
    /// Add the formulas `report` does not have yet, in worksheet, row and
    /// column order. An error leaves it ready to go on from the same cell.
    pub(super) fn report(
        &self,
        evaluator: &FormulaEvaluator<'_, Self>,
        tolerance: f64,
        report: &mut Report,
    ) -> Result<()> {
        let mut done = report.formulas.len();
        for sheet in 0..self.names.len() {
            let formulas = &self.sheet(sheet)?.formulas;
            let skipped = done.min(formulas.len());
            done -= skipped;
            for (row, column, formula) in &formulas[skipped..] {
                let (row, column) = (*row, *column);
                let (computed, status) = if formula.volatile {
                    (formula.cached.clone(), Status::Volatile)
                } else {
                    let computed = self.compute(evaluator, sheet, row, column)?;
                    let status = match (&computed, &formula.cached) {
                        (None, _) => Status::Unsupported,
                        (Some(_), None) => Status::Uncached,
                        (Some(computed), Some(cached)) => {
                            if computed.agrees(cached, tolerance) {
                                Status::Match
                            } else {
                                Status::Mismatch
                            }
                        },
                    };
                    (computed, status)
                };
                report
                    .formulas
                    .try_reserve(1)
                    .map_err(|source| crate::transaction::Error::Allocation { source })?;
                report.formulas.push(Formula {
                    sheet,
                    row,
                    column,
                    text: formula.text.clone(),
                    cached: formula.cached.clone(),
                    computed,
                    status,
                });
            }
        }
        Ok(())
    }

    /// Compute one formula cell whose chain may be longer than the limit.
    /// Unless this is the `last` attempt, a formula that runs out of stack
    /// ends it, and the next attempt has more.
    pub(super) fn resolve(
        &self,
        evaluator: &FormulaEvaluator<'_, Self>,
        (sheet, row, column): (usize, u32, u32),
        last: bool,
    ) -> Result<Option<Value>> {
        match self.compute(evaluator, sheet, row, column) {
            // A chain that runs down the sheet resolves without deep
            // recursion when its earlier formulas are computed first.
            Err(error) if self.is_final_depth(&error, last) => {
                self.warm(evaluator, sheet, (row, column), last)?;
                self.compute(evaluator, sheet, row, column)
            },
            other => other,
        }
    }

    /// Whether a larger stack would not help a chain that runs too deep. The
    /// engine names a maximum below the chain limit when the stack ended it.
    fn is_final_depth(&self, error: &crate::Error, last: bool) -> bool {
        match error.leaf() {
            crate::error::Source::Calc(Error::Limit {
                kind: LimitKind::Depth,
                maximum,
                ..
            }) => last || *maximum >= self.max_depth,
            _ => false,
        }
    }

    /// Compute, in row-major order, the formulas of `sheet` before `until`,
    /// filling the engine's cache. Chains that still run too deep are left
    /// for the final evaluation to report.
    fn warm(
        &self,
        evaluator: &FormulaEvaluator<'_, Self>,
        sheet: usize,
        until: (u32, u32),
        last: bool,
    ) -> Result<()> {
        for (row, column, _) in &self.sheet(sheet)?.formulas {
            if (*row, *column) >= until {
                break;
            }
            match self.compute(evaluator, sheet, *row, *column) {
                Err(error) if self.is_final_depth(&error, last) => {},
                other => {
                    other?;
                },
            }
        }
        Ok(())
    }
}
