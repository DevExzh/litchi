//! Two-cell worksheet chart anchors and their inclusive cell ranges.

use litchi_core::FileFormat;
use litchi_sheet::{COLUMNS, ROWS, Rect};
#[cfg(not(feature = "xlsx"))]
use litchi_xlsb::{builder::chart::Anchor, drawing::edit::COLUMN_EMU, drawing::edit::ROW_EMU};
#[cfg(feature = "xlsx")]
use litchi_xlsx::{builder::chart::Anchor, drawing::edit::COLUMN_EMU, drawing::edit::ROW_EMU};

use super::error;
use crate::error::{Code, Result};

/// The cells an `anchor` value covers, as `[x, y, width, height]`; `None`
/// when it is not an A1 range.
pub(crate) fn anchor_range(anchor: &str) -> Option<[u32; 4]> {
    let anchor = anchor.trim().replace('$', "");
    if let Ok(rect) = Rect::from_a1(&anchor) {
        let start = rect.start();
        return Some([
            start.column().get(),
            start.row().get(),
            rect.columns(),
            rect.rows(),
        ]);
    }
    // A single cell spans four columns and two rows.
    let cell = litchi_core::selector::CellRef::parse(&anchor)?;
    Some([cell.column(), cell.row(), 4, 2])
}

/// Resolve a chart range with the same inclusive cell bounds as pictures and shapes.
pub(super) fn chart_anchor(anchor: &str, format: FileFormat) -> Result<[u32; 4]> {
    anchor_range(anchor).ok_or_else(|| {
        error(Code::InvalidValue, "the anchor is not an A1 range", format)
            .with_property_wire("anchor")
    })
}

// The outer grid edges have no following cell. Use a full cell offset
// on the last marker, with the same units as other worksheet drawings.
pub(super) fn chart_bounds(
    [x, y, width, height]: [u32; 4],
    ranged: bool,
    format: FileFormat,
) -> Result<Anchor> {
    let col = x.saturating_add(width);
    let row = y.saturating_add(height);
    if x >= COLUMNS || y >= ROWS || col > COLUMNS || row > ROWS {
        return Err(error(
            Code::OutOfRange,
            "the chart extends past the worksheet",
            format,
        )
        .with_property_wire(if ranged { "anchor" } else { "width" }));
    }
    let mut anchor = Anchor::new(x, y, col, row);
    if col == COLUMNS {
        anchor.to_col -= 1;
        anchor.to_col_offset = COLUMN_EMU;
    }
    if row == ROWS {
        anchor.to_row -= 1;
        anchor.to_row_offset = ROW_EMU;
    }
    Ok(anchor)
}

/// OfficeCLI's cell geometry `[x, y, width, height]` of a two-cell anchor.
pub(crate) fn anchor_cells(anchor: &Anchor) -> [u32; 4] {
    [
        anchor.from_col,
        anchor.from_row,
        anchor.to_col.saturating_sub(anchor.from_col)
            + u32::from(anchor.to_col == COLUMNS - 1 && anchor.to_col_offset == COLUMN_EMU),
        anchor.to_row.saturating_sub(anchor.from_row)
            + u32::from(anchor.to_row == ROWS - 1 && anchor.to_row_offset == ROW_EMU),
    ]
}

/// The place a chart `set` asks for.
#[derive(Default)]
pub(crate) struct Geometry {
    /// `x`, `y`, `width` and `height`, as given.
    pub(super) cells: [Option<u32>; 4],
    /// `anchor`, which wins over the single measures.
    pub(super) range: Option<[u32; 4]>,
}

impl Geometry {
    pub(crate) fn is_empty(&self) -> bool {
        self.range.is_none() && self.cells.iter().all(Option::is_none)
    }

    /// The new anchor of a chart that sits at `current`; `None` stands for a
    /// chart without a two-cell anchor.
    ///
    /// The single measures count cells, so the chart keeps the offsets of its
    /// markers; an `anchor` range starts and ends at cell borders.
    pub(crate) fn resolve(&self, current: Option<&Anchor>, format: FileFormat) -> Result<Anchor> {
        let current = current.ok_or_else(|| {
            error(
                Code::UnsupportedCapability,
                "only a chart placed by a two-cell anchor can be moved",
                format,
            )
            .with_property_wire(if self.range.is_some() { "anchor" } else { "x" })
        })?;
        if let Some(range) = self.range {
            return chart_bounds(range, true, format);
        }
        let old = anchor_cells(current);
        let cells = [0, 1, 2, 3].map(|slot| self.cells[slot].unwrap_or(old[slot]));
        if cells == old {
            return Ok(current.clone());
        }
        let mut anchor = chart_bounds(cells, false, format)?;
        anchor.from_col_offset = current.from_col_offset;
        anchor.from_row_offset = current.from_row_offset;
        // An offset that stands for the outer edge of the grid is no offset
        // into a cell.
        if anchor.to_col_offset == 0 && old[2] == current.to_col.saturating_sub(current.from_col) {
            anchor.to_col_offset = current.to_col_offset;
        }
        if anchor.to_row_offset == 0 && old[3] == current.to_row.saturating_sub(current.from_row) {
            anchor.to_row_offset = current.to_row_offset;
        }
        Ok(anchor)
    }
}
