//! The covered slot exposed by deleting the first band of a merge has
//! default cell formatting. Perpendicular shared edges move with their
//! neighbors, and the exposed outer sides get PowerPoint's one-point line.
use super::{Part, Result, TableChange, TableShape, unsupported, word};
use crate::writer::{
    escher::ChildAnchor,
    table::{CellBorder, append_inserted_cell, border_line},
};

pub(super) fn empty_cell(part: Part<'_>) -> Result<Vec<u8>> {
    super::rewrite::removable(part.shape)?;
    let mut shape = Vec::new();
    let body = crate::writer::escher::build_client_textbox("", 4).map_err(|_| unsupported())?;
    // Explicitly disable fill and line. Omitting fUsefFilled gives the
    // cell a white background when PowerPoint reconstructs the table.
    let style = [0xbf, 1, 0, 0, 0x10, 0, 0xff, 1, 0, 0, 8, 0];
    append_inserted_cell(&mut shape, word(part.shape, 16)?, &body, [0; 4], &style)
        .map_err(|_| unsupported())?;
    Ok(shape)
}

#[derive(Default)]
pub(super) struct Edges {
    width: usize,
    // One bit per horizontal or vertical segment beginning at a vertex.
    vertices: Vec<u8>,
    lines: Vec<[usize; 4]>,
}

impl Edges {
    pub(super) fn plan(table: &TableShape, change: TableChange) -> Self {
        if let TableChange::Merge {
            row,
            column,
            columns,
            rows,
        } = change
        {
            let (r, c) = (row.get(), column.get());
            let (w, h) = table.cell_span(r, c).unwrap_or_default();
            let mut edges = Self {
                width: table.columns() + 1,
                vertices: vec![0; (table.columns() + 1) * (table.rows() + 1)],
                lines: Vec::new(),
            };
            for x in c + 1..c + columns.max(w) {
                if w == 1 || columns == 1 {
                    edges.add([x, r, x, r + rows.max(h)]);
                }
            }
            for y in r + 1..r + rows.max(h) {
                if h == 1 || rows == 1 {
                    edges.add([c, y, c + columns.max(w), y]);
                }
            }
            // A merge clips existing lines. A split draws the exposed edges.
            if (w, h) == (1, 1) {
                edges.lines.clear();
            }
            return edges;
        }
        let (row, at) = match change {
            TableChange::RemoveRow(at) => (true, at.get()),
            TableChange::RemoveColumn(at) => (false, at.get()),
            _ => return Self::default(),
        };
        let mut edges = Self::default();
        for (r, c, w, h) in table.merged_cells() {
            let (start, depth) = if row { (r, h) } else { (c, w) };
            if start != at || depth == 1 {
                continue;
            }
            if edges.vertices.is_empty() {
                edges.width = table.columns() + 1;
                edges.vertices.resize(edges.width * (table.rows() + 1), 0);
            }
            let right = c + w - usize::from(!row);
            let bottom = r + h - usize::from(row);
            // A preceding cell owns the shared top or left. The following
            // band retains its independent dividers across the far edge.
            if c == 0 {
                edges.add([c, r, c, bottom]);
            }
            if r == 0 {
                edges.add([c, r, right, r]);
            }
            if row || c + w == table.columns() {
                edges.add([right, r, right, bottom]);
            }
            if !row || r + h == table.rows() {
                edges.add([c, bottom, right, bottom]);
            }
        }
        edges
    }

    fn add(&mut self, edge: [usize; 4]) {
        let [x, y, right, bottom] = edge;
        let axis = usize::from(x == right);
        for i in edge[axis]..edge[axis + 2] {
            let at = if axis == 0 {
                y * self.width + i
            } else {
                i * self.width + x
            };
            self.vertices[at] |= 1 << axis;
        }
        self.lines.push([x, y, right, bottom]);
    }

    /// A single line may continue beyond the affected cell. Only split
    /// out the replaced segments, keeping the original ID for the first run.
    pub(super) fn clip(&self, part: Part<'_>, emit: &mut dyn FnMut(Part<'_>, bool)) -> bool {
        let [x, y, right, _] = part.rect;
        let axis = usize::from(x == right);
        let mut start = None;
        let mut emitted = false;
        for i in part.rect[axis]..=part.rect[axis + 2] {
            let at = if axis == 0 {
                y * self.width + i
            } else {
                i * self.width + x
            };
            if i < part.rect[axis + 2] && self.vertices[at] & (1 << axis) == 0 {
                start.get_or_insert(i);
            } else if let Some(lo) = start.take() {
                let mut piece = part;
                piece.rect[axis] = lo;
                piece.rect[axis + 2] = i;
                emit(piece, emitted);
                emitted = true;
            }
        }
        emitted
    }

    pub(super) fn is_empty(&self) -> bool {
        self.lines.is_empty()
    }

    pub(super) fn append(
        self,
        out: &mut Vec<u8>,
        ids: &mut Vec<usize>,
        xs: &[i32],
        ys: &[i32],
    ) -> Result<()> {
        for [x, y, right, bottom] in self.lines {
            let bounds = ChildAnchor {
                left: xs[x],
                top: ys[y],
                right: xs[right],
                bottom: ys[bottom],
            };
            ids.push(out.len() + 16);
            out.extend(
                border_line(
                    0,
                    bounds,
                    usize::from(x != right),
                    CellBorder {
                        color: 0,
                        width_pt: 1,
                    },
                )
                .map_err(|_| unsupported())?,
            );
        }
        Ok(())
    }
}
