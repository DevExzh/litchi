//! Preserve the unassigned dimension and charge the union of both rectangles.
use super::{Code, Position, Result, TextTarget, error};
use crate::format::pptx::node::TableItem;

impl TableItem {
    pub(in crate::format::pptx::write) fn anchor(&self) -> Result<Option<TableItem>> {
        let Some((row, column)) = self
            .table
            .table_index()?
            .format_anchor(self.row as usize, self.column as usize)?
        else {
            return Ok(None);
        };
        Ok(Some(Self {
            table: self.table.clone(),
            row: row as u32,
            column: column as u32,
        }))
    }
}

pub(super) fn target(cell: &TableItem, values: &super::TextValues) -> Result<(TextTarget, usize)> {
    let span = values.span;
    // Splitting through a continuation changes the same rectangle as
    // splitting through its first cell. Other merges still start at the
    // addressed cell and must not overlap a neighbour.
    let anchor = if span.into_iter().flatten().all(|n| n == 1) {
        cell.anchor()?
    } else {
        None
    };
    if anchor.is_some() && values.text.is_some() {
        return Err(error(
            Code::UnsupportedProperty,
            "Edit the first cell of the merged range to replace visible text. Split the range to edit hidden text.",
        ).with_property_wire("text"));
    }
    let cell = anchor.as_ref().unwrap_or(cell);
    let mut area = 1usize;
    let shape = cell.table.handle.position();
    let row = Position::new(cell.row as usize);
    let column = Position::new(cell.column as usize);
    let target = match span {
        [None, None] => TextTarget::Cell { shape, row, column },
        [columns, rows] => {
            let current = cell.merge_markers()?;
            let [old_width, old_height] = [current[0], current[1]].map(|n| n.unwrap_or(1) as usize);
            let width = columns.map_or(old_width, usize::from);
            let height = rows.map_or(old_height, usize::from);
            // Both newly covered cells and cells released by a
            // shrink are targets. Count the intersection once.
            area = old_width
                .saturating_mul(old_height)
                .saturating_sub(old_width.min(width).saturating_mul(old_height.min(height)))
                .saturating_add(width.saturating_mul(height));
            let dimension = |n| {
                u16::try_from(n)
                    .map_err(|_| error(Code::InvalidValue, "existing cell span is too large"))
            };
            TextTarget::CellMerge {
                shape,
                row,
                column,
                columns: dimension(width)?,
                rows: dimension(height)?,
            }
        },
    };

    Ok((target, area))
}
