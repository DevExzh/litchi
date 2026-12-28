//! Evaluate an array before staging it, using a private calculation grid.

use super::{CellValue, File, Grid, Options, is_volatile, normalize};
use crate::format::xlsx::write::refresh::{cache_value, cache_value_bytes, scalar_inputs};
use litchi_sheet::formula::{Expr, Target, text};
use litchi_xlsx::{Rect, Value};

/// A scalar result fills the entire rectangle. For arithmetic on equally
/// shaped input ranges each output uses the corresponding input cells.
/// Functions consuming whole ranges retain their original arguments.
pub(crate) fn results(
    file: &File,
    sheet: usize,
    area: Rect,
    formula: &str,
    mut budget: usize,
) -> Option<Vec<Value>> {
    if is_volatile(formula) {
        return None;
    }
    let mut grid = Grid::new(file, &Options::new(), true).ok()?;
    let mut loaded = grid.load(sheet).ok()?;
    let expr = text::parse(formula).ok()?;
    let mut project = false;
    let mut calls = false;
    expr.walk(&mut |e| match e {
        Expr::Call(..) => calls = true,
        Expr::Reference(r) if matches!(r.target, Target::Area(..)) => project = true,
        _ => {},
    });
    let start = area.start();
    let count = area.rows() as usize * area.columns() as usize;
    if count > grid.max_cells {
        return None;
    }
    let projected = project && !calls;
    let mut results = Vec::new();
    results.try_reserve_exact(count).ok()?;
    for n in 0..count {
        let row = n / area.columns() as usize;
        let col = n % area.columns() as usize;
        let (r, c) = (
            start.row().get() + row as u32,
            start.column().get() + col as u32,
        );
        if n == 0 || projected {
            let formula = if projected {
                let mut element = expr.clone();
                let mut valid = true;
                element.walk_mut(&mut |e| {
                    if let Expr::Reference(reference) = e
                        && let Target::Area(mut first, last) = reference.target
                    {
                        valid &= last.row + 1 == first.row + area.rows()
                            && last.column + 1 == first.column + area.columns();
                        first.row += row as u32;
                        first.column += col as u32;
                        reference.target = Target::Cell(first);
                    }
                });
                if !valid {
                    return None;
                }
                text::print(&element)
            } else {
                normalize(formula).into_owned()
            };
            loaded.cells.insert(
                (r + 1, c + 1),
                CellValue::Formula {
                    formula,
                    cached_value: None,
                    is_array: true,
                    array_range: None,
                },
            );
        } else {
            // Reading an old follower would supply a stale input.
            loaded.cells.insert(
                (r + 1, c + 1),
                CellValue::Formula {
                    formula: String::new(),
                    cached_value: None,
                    is_array: true,
                    array_range: None,
                },
            );
        }
    }
    grid.sheets.get(sheet)?.set(loaded).ok()?;
    let evaluator = grid.evaluator().with_array_formula_filter(scalar_inputs);
    for n in 0..count {
        let value = if n == 0 || projected {
            let r = start.row().get() + (n / area.columns() as usize) as u32;
            let c = start.column().get() + (n % area.columns() as usize) as u32;
            cache_value(&grid.compute(&evaluator, sheet, r, c).ok()??)?
        } else {
            results.first().cloned()?
        };
        budget = budget.checked_sub(cache_value_bytes(&value))?;
        results.push(value);
    }
    Some(results)
}
