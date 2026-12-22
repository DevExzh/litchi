//! Perimeter and divider strokes of merged grid cells.
use super::{
    CellBorder, CellEdge, Result, TableCells, TextAssignment, TextProperties, TextTarget,
    cell_merge, invalid_property_value,
};
use litchi_core::Position;

impl<'a> TextAssignment<'a> {
    /// Apply strokes to exposed edges of a physical grid cell, including
    /// covered cells. Edges inside a merged rectangle are left untouched.
    #[must_use]
    pub fn table_edges(
        shape: Position,
        row: Position,
        column: Position,
        borders: &'a [(CellEdge, Option<CellBorder>)],
    ) -> Self {
        let properties = TextProperties::default().with_cell_borders(borders);
        Self {
            target: TextTarget::Cell { shape, row, column },
            properties,
            table_edges: true,
        }
    }
}

impl TableCells {
    pub(super) fn exposed_edges(
        &self,
        frame: &[u8],
        row: usize,
        column: usize,
        borders: &[(CellEdge, Option<CellBorder>)],
    ) -> Result<Vec<(CellEdge, Option<CellBorder>)>> {
        let merge = |y: usize, x: usize| cell_merge(self.cell(frame, y, x)?.xml, true);
        let here = merge(row, column)?;
        let mut visible = Vec::with_capacity(borders.len());
        for &(edge, stroke) in borders {
            let seam = match edge {
                CellEdge::Left => here.h_merge,
                CellEdge::Top => here.v_merge,
                CellEdge::Right => {
                    column + 1 < self.index.rows[row].cells.len() && merge(row, column + 1)?.h_merge
                },
                CellEdge::Bottom => {
                    row + 1 < self.index.rows.len() && merge(row + 1, column)?.v_merge
                },
                _ => return Err(invalid_property_value("table edges cannot be diagonal")),
            };
            if !seam {
                visible.push((edge, stroke));
            }
        }
        Ok(visible)
    }
}
