use crate::{FormulaEvaluator, evaluator_tests::Book};
use litchi_core::sheet::{CellValue, Error, LimitKind, Result};

/// Cells of column A, each made from `formula` with `#` replaced by a
/// reference to the next row. The last one holds 4.
fn chain(cells: u32, formula: &str) -> Book {
    Book {
        names: vec!["Sheet1".into()],
        cells: (1..=cells)
            .map(|row| {
                let value = if row == cells {
                    CellValue::Int(4)
                } else {
                    CellValue::Formula {
                        formula: formula.replace('#', &format!("A{}", row + 1)),
                        cached_value: None,
                        is_array: false,
                        array_range: None,
                    }
                };
                ((row, 1), value)
            })
            .collect(),
    }
}

/// Evaluate A1 on a thread with a stack of 512 KiB.
fn first(book: &Book, max_depth: usize) -> Result<CellValue> {
    std::thread::scope(|scope| {
        std::thread::Builder::new()
            .stack_size(512 << 10)
            .spawn_scoped(scope, || {
                let evaluator = FormulaEvaluator::new(book).with_max_depth(max_depth);
                let mut evaluation = std::pin::pin!(evaluator.evaluate_cell("Sheet1", 1, 1));
                let mut context = std::task::Context::from_waker(std::task::Waker::noop());
                match evaluation.as_mut().poll(&mut context) {
                    std::task::Poll::Ready(value) => value,
                    std::task::Poll::Pending => panic!("evaluation needs no transport"),
                }
            })
            .unwrap()
            .join()
            .unwrap()
    })
}

fn nested(levels: usize) -> String {
    format!("{}#{}", "ROUND(".repeat(levels), ",2)".repeat(levels))
}

#[test]
fn chains_of_ordinary_formulas_are_calculated() {
    for (cells, formula, expected) in [
        (64, "IFERROR(ROUND(#+1,2),0)".to_owned(), 67.0),
        (
            64,
            "IF(TRUE,MAX(0,ROUND(ABS(MIN(#,9)),2)),0)".to_owned(),
            4.0,
        ),
        (64, nested(20), 4.0),
        (3, nested(64), 4.0),
        // Excel's nesting limit in each cell of the longest default chain.
        (64, nested(64), 4.0),
    ] {
        let value = first(&chain(cells, &formula), 64);
        assert_eq!(
            value.as_ref().ok().and_then(crate::engine::to_number),
            Some(expected),
            "{cells} cells of {formula}: {value:?}"
        );
    }
}

#[test]
fn a_raised_chain_limit_counts() {
    let book = chain(1_500, "IFERROR(ROUND(#+1,2),0)");
    assert!(matches!(
        first(&book, 64),
        Err(Error::Limit {
            kind: LimitKind::Depth,
            observed: 65,
            maximum: 64,
        })
    ));
    let value = first(&book, 1_500).unwrap();
    assert_eq!(crate::engine::to_number(&value), Some(1_503.0));
}

#[test]
fn a_formula_too_deep_for_any_stack_is_refused() {
    let levels = 1_000_000;
    let book = chain(
        2,
        &format!("{}#{}", "ABS(".repeat(levels), ")".repeat(levels)),
    );
    assert!(matches!(
        first(&book, 64),
        Err(Error::Limit {
            kind: LimitKind::Depth,
            ..
        })
    ));
}
