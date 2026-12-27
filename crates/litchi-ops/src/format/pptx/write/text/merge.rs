//! Preserve the unassigned dimension and charge the union of both rectangles.
use super::{Code, Position, Result, TextTarget, error};
use crate::format::pptx::{node::TableItem, visual};

pub(super) fn target(cell: &TableItem, span: [Option<u16>; 2]) -> Result<(TextTarget, usize)> {
    let mut area = 1usize;
    let shape = cell.table.handle.position();
    let row = Position::new(cell.row as usize);
    let column = Position::new(cell.column as usize);
    let target = match span {
        [None, None] => TextTarget::Cell { shape, row, column },
        [columns, rows] => {
            let index = cell.table.table_index()?;
            let current = index
                .cell(row.get(), column.get())?
                .map(|c| visual::cell_merge(c.xml()?))
                .transpose()?
                .unwrap_or_default();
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
