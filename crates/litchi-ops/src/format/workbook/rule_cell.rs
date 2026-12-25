//! The cell the formulas of a conditional format count from.

use super::Label;

/// The label of the cell a conditional format's formulas count from: the
/// smallest row and column over all its ranges, as Excel stores them.
pub(crate) fn rule_cell(first_cells: impl IntoIterator<Item = (u32, u32)>) -> String {
    let (row, column) = litchi_sheet::formula::rule_origin(first_cells).unwrap_or_default();
    Label::cell(column, row).as_str().to_owned()
}

/// [`rule_cell`] of ranges in A1 notation.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) fn rule_cell_of<'a>(ranges: impl IntoIterator<Item = &'a str>) -> String {
    rule_cell(ranges.into_iter().filter_map(|range| {
        let range = litchi_sheet::formula::text::parse_range(range)?;
        Some((range.0, range.1))
    }))
}

/// A formula of a conditional format whose stored base cell is `from`,
/// restated for the cell `to`. Text that is no formula stays as it is.
#[cfg(feature = "ods")]
pub(crate) fn restate(formula: &str, from: (u32, u32), to: (u32, u32)) -> Option<String> {
    use litchi_sheet::formula::{rebase, text};
    let mut expr = text::parse(formula).ok()?;
    rebase(&mut expr, from, to);
    Some(text::print(&expr))
}
