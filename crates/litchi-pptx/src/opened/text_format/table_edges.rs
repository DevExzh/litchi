//! Perimeter and divider strokes of merged grid cells.
use super::{
    CellBorder, CellEdge, Result, TableCells, TextAssignment, TextProperties, TextTarget,
    cell_merge, invalid_property_value,
};
use litchi_core::Position;

type Assignment = Option<Option<CellBorder>>;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Edges<'a> {
    Cell,
    Explicit,
    Grid(&'a [Assignment; 6]),
}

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
            table_edges: Edges::Explicit,
        }
    }

    /// Assign the applicable table strokes to a grid position. The six
    /// slots are left, right, top, bottom, horizontal and vertical.
    /// A missing slot leaves the edge alone. An inner None clears it.
    #[must_use]
    pub fn table_strokes(
        shape: Position,
        row: Position,
        column: Position,
        strokes: &'a [Option<Option<CellBorder>>; 6],
        fill: Option<super::CellFill>,
    ) -> Self {
        let mut properties = TextProperties::default();
        if let Some(fill) = fill {
            properties = properties.with_fill(Some(fill));
        }
        Self {
            target: TextTarget::Cell { shape, row, column },
            properties,
            table_edges: Edges::Grid(strokes),
        }
    }
}

impl TableCells {
    pub(super) fn exposed_edges(
        &self,
        frame: &[u8],
        row: usize,
        column: usize,
        edit: &TextAssignment<'_>,
    ) -> Result<Vec<(CellEdge, Option<CellBorder>)>> {
        let cell = self.cell(frame, row, column)?;
        let here = cell_merge(cell.xml, true)?;
        let covered = here.h_merge || here.v_merge;
        let mut visible = Vec::new();
        let rows = self.index.rows.len();
        let cols = self.index.rows[row].cells.len();
        // The anchor draws all four sides of the logical rectangle, even
        // when the rightmost or bottommost physical cell is a continuation.
        let last_col = column.saturating_add(if covered { 1 } else { here.grid_span as usize });
        let last_row = row.saturating_add(if covered { 1 } else { here.row_span as usize });
        if let Edges::Grid(strokes) = edit.table_edges {
            for (i, outer) in [column == 0, last_col == cols, row == 0, last_row == rows]
                .into_iter()
                .enumerate()
            {
                if let Some(stroke) = strokes[if outer { i } else { 5 - i / 2 }] {
                    if matches!(stroke,Some(CellBorder::Stroke {width,..}) if width>20_116_800) {
                        return Err(invalid_property_value(
                            "the cell border width exceeds the DrawingML range",
                        ));
                    }
                    visible.push((CellEdge::ALL[i], stroke));
                }
            }
        } else {
            visible.extend_from_slice(edit.properties.borders);
        }
        if covered && !visible.is_empty() {
            // Some producers duplicate the perimeter on continuations.
            // Keep existing copies in sync without adding hidden strokes.
            let xml = cell.xml;
            let node = super::root(xml)?;
            let kids = super::drawing_children(xml, &node, Some(cell.scope.as_ref()))?;
            let Some(props) = super::child(xml, &kids, b"tcPr") else {
                return Ok(Vec::new());
            };
            let scope = super::element_scope(xml, &node, &cell.scope)?;
            let lines = super::drawing_children(xml, props, Some(&scope))?;
            let right = column + 1 == cols
                || !cell_merge(self.cell(frame, row, column + 1)?.xml, false)?.h_merge;
            let bottom = row + 1 == rows
                || !cell_merge(self.cell(frame, row + 1, column)?.xml, false)?.v_merge;
            let exposed = [!here.h_merge, right, !here.v_merge, bottom];
            visible.retain(|(edge, _)| {
                exposed.get(*edge as usize) == Some(&true)
                    && super::child(xml, &lines, edge.local().as_bytes()).is_some()
            });
        }
        Ok(visible)
    }
}
