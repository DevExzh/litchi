//! The expression stack can cross cell boundaries. A chain of individually
//! shallow formulas must share a limit while the synchronous evaluator runs.

use crate::parser::Expr;
use litchi_core::sheet::{Error, LimitKind, Result};
use std::cell::Cell;

thread_local! {
    static ACTIVE: Cell<usize> = const { Cell::new(0) };
}

// Allow the usual chain of 64 cells each calling a function on a reference.
// Account for dispatch and cell lookup frames in addition to expression nodes.
const MAX_ACTIVE: usize = 64 * (4 + 2);

pub(super) struct Frame(usize);

impl Frame {
    pub(super) fn enter(expr: &Expr) -> Result<Self> {
        let previous = ACTIVE.get();
        let observed = previous
            + match expr {
                Expr::FunctionCall { .. } => 4,
                Expr::Reference { .. } | Expr::Name(_) => 2,
                _ => 1,
            };
        if observed > MAX_ACTIVE {
            return Err(Error::Limit {
                kind: LimitKind::Depth,
                observed,
                maximum: MAX_ACTIVE,
            });
        }
        ACTIVE.set(observed);
        Ok(Self(previous))
    }
}

impl Drop for Frame {
    fn drop(&mut self) {
        ACTIVE.set(self.0);
    }
}

#[cfg(test)]
#[tokio::test]
async fn nested_calls_share_the_budget_across_cells() {
    use crate::{FormulaEvaluator, evaluator_tests::Book};
    use litchi_core::sheet::CellValue;

    let book = Book {
        names: vec!["Sheet1".into()],
        cells: (1..=10)
            .map(|row| {
                let text = format!("{}A{}{}", "ABS(".repeat(32), row + 1, ")".repeat(32));
                (
                    (row, 1),
                    CellValue::Formula {
                        formula: text,
                        cached_value: None,
                        is_array: false,
                        array_range: None,
                    },
                )
            })
            .collect(),
    };
    let evaluator = FormulaEvaluator::new(&book);
    assert!(matches!(
        evaluator.evaluate_cell("Sheet1", 1, 1).await,
        Err(Error::Limit {
            kind: LimitKind::Depth,
            ..
        })
    ));
    assert!(evaluator.evaluate_cell("Sheet1", 10, 1).await.is_ok());
}
