//! Quote prefixes, which change a cell's XF and never its content.

use super::super::feature_write::native;
use super::cells::format_cells;
use super::{CellTarget, Result, SemanticLimits, WriteCommit, Xls, finish_commit};
use litchi_xls::sheet_features::edit::CellAppearance;

/// Remap the XFs of stored cells, whose text may exceed what a patch of cell
/// contents holds. Absent cells become formatted blanks first. A worksheet
/// layout the remap cannot represent takes the cell-by-cell edit.
pub(super) fn set(
    file: &Xls,
    targets: &[CellTarget],
    change: &CellAppearance,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let stored: Vec<_> = targets
        .iter()
        .filter(|t| t.present)
        .map(|t| (t.sheet, t.reference))
        .collect();
    let remapped = if stored.is_empty() {
        None
    } else if stored.len() == targets.len() {
        Some(file.set_appearance(&stored, change, limits))
    } else {
        let blanks = format_cells(file, targets.iter().filter(|t| !t.present), change, limits)?;
        Some(
            blanks
                .with_cell_appearance(&stored, change)
                .map_err(native)
                .and_then(|commit| file.publish_features(commit, limits)),
        )
    };
    let error = match remapped {
        Some(Ok(commit)) => return Ok(commit),
        Some(Err(error)) => Some(error.with_property_wire("quotePrefix")),
        None => None,
    };
    format_cells(file, targets, change, limits)
        .and_then(|commit| finish_commit(file, commit, 1, limits))
        .map_err(|scalar| error.unwrap_or(scalar))
}
