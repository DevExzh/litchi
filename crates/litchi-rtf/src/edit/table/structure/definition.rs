//! Copy the neighbouring definition, including Word's closing definition.
//! Keep the row controls separate from each cell's controls so a resize
//! changes only the grid and the width preferences.

use super::super::Word;
use super::{C, Edit, Error, MAX_TABLE_CELLS_PER_ROW, boundary, cell_text, unsafe_row};

#[derive(Default)]
pub(super) struct Definition {
    row: Vec<u8>,
    left: i32,
    cells: Vec<Cell>,
}

#[derive(Default)]
struct Cell {
    controls: Vec<u8>,
    width: Vec<u8>,
    edge: i32,
}

impl Definition {
    pub(super) fn read(input: &str, words: &[Word<'_>]) -> Result<Self, Error> {
        let mut result = Self::default();
        let mut cell = Cell::default();
        let mut in_cell = false;
        for w in words {
            let bytes = input
                .as_bytes()
                .get(w.span.clone())
                .ok_or_else(unsafe_row)?;
            match w.control {
                C::TableRowHeight(_)
                | C::TableRowHeader(_)
                | C::TableRowIndex(_)
                | C::TableRowBandIndex(_)
                | C::TableLastRow(_)
                | C::TableCellMerge(..)
                | C::Unknown(..) => continue,
                C::TableRowLeft(Some(n)) => result.left = *n,
                C::CellX(x) => {
                    cell.edge = *x;
                    result.cells.push(std::mem::take(&mut cell));
                    in_cell = true;
                    continue;
                },
                _ => {},
            }
            in_cell |= w.name.starts_with("cl");
            if matches!(w.name, "clwWidth" | "clftsWidth") {
                cell.width.extend_from_slice(bytes);
            } else if in_cell {
                cell.controls.extend_from_slice(bytes);
            } else {
                result.row.extend_from_slice(bytes);
            }
        }
        Ok(result)
    }

    pub(super) fn append_cell(self, width: u16) -> Result<Vec<u8>, Error> {
        let mut last = self.cells.into_iter().next_back().ok_or_else(unsafe_row)?;
        boundary(
            &mut last.controls,
            last.edge.saturating_add(i32::from(width)),
            width,
        )?;
        Ok(last.controls)
    }

    pub(super) fn rows(
        &self,
        edit: &Edit,
        counts: &[usize],
        out: &mut Vec<u8>,
    ) -> Result<(), Error> {
        let width = self
            .cells
            .last()
            .ok_or_else(unsafe_row)?
            .edge
            .saturating_sub(self.left);
        let mut unchanged = true;
        let mut available = self.cells.len();
        for &n in counts {
            if !(1..=MAX_TABLE_CELLS_PER_ROW).contains(&n) {
                return Err(unsafe_row());
            }
            unchanged &= n == self.cells.len();
            available = available.min(n);
            out.extend_from_slice(&self.row);
            let mut previous = self.left;
            for i in 0..n {
                let c = self
                    .cells
                    .get(i.min(available - 1))
                    .ok_or_else(unsafe_row)?;
                out.extend_from_slice(&c.controls);
                if unchanged {
                    out.extend_from_slice(&c.width);
                    out.extend_from_slice(format!(r"\cellx{}", c.edge).as_bytes());
                } else {
                    let edge = self.left + width.saturating_mul((i + 1) as i32) / n as i32;
                    let size =
                        u16::try_from(edge.saturating_sub(previous)).map_err(|_| unsafe_row())?;
                    boundary(out, edge, size)?;
                    previous = edge;
                }
                edit.admit_replacement(out.len())?;
            }
            for _ in 0..n {
                cell_text(out, "")?;
            }
            out.extend_from_slice(br"\row ");
            edit.admit_replacement(out.len())?;
        }
        Ok(())
    }
}
