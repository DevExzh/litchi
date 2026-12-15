//! OpenDocument Spreadsheet output from the authoring workbook.
mod formula;
pub(super) mod source;
pub(super) mod strict;
mod write;

pub(super) use write::write_with_page;

/// Release a scalar formula tree only after successful translation. Keep
/// errors, missing caches and name-dependent expressions on the normal path
/// so the writer can account for losses in original cell order.
pub(super) fn prepare_formula(
    storage: &mut super::model::SheetStorage,
    row: u32,
    column: u32,
    value: &super::model::Value,
    formula: &mut Option<Box<super::model::Formula>>,
) {
    use super::model::{FormulaKind, Value};
    if *value != Value::Blank
        && let Some(f) = formula
        && matches!(f.kind, FormulaKind::Normal)
        && !matches!(f.expr, super::formula::Expr::Error(_))
        && super::xlsx::read::independent_formula(&f.expr)
        && let Ok(text) = formula::formula(&f.expr)
    {
        storage.open_formulas.insert((row, column), text);
        *formula = None;
    }
}
