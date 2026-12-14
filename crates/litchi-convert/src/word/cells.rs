//! Source table defaults and the usable width of a Word table cell.
use super::model::{Block, CellMargins, Inline, Table};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

pub(super) fn table() -> Table {
    let mut table = Table::default();
    // Omitting tblCellMar lets Word reserve horizontal space even when
    // the source had no padding. Share the zero defaults across the grid.
    table.props.cell_margins = CellMargins {
        left: Some(0),
        right: Some(0),
        top: Some(0),
        bottom: Some(0),
    };
    table
}

pub(super) fn check_widths(table: &Table, rec: &mut Recorder<'_>) -> Result<()> {
    let defaults = table.props.cell_margins;
    for cell in table.rows.iter().flat_map(|row| &row.cells) {
        let Some(width) = cell.props.width else {
            continue;
        };
        let margins = cell.props.margins;
        let usable = width
            .saturating_sub(margins.left.or(defaults.left).unwrap_or(0))
            .saturating_sub(margins.right.or(defaults.right).unwrap_or(0));
        // In the absence of renderer font metrics, reserve one em for a
        // printable glyph. A no-wrap cell must also fit the full run.
        let cramped = cell.blocks.iter().any(|block| match block {
            Block::Paragraph(p) => p.inlines.iter().any(|item| match item {
                Inline::Text { text, props } if !text.is_empty() => {
                    let units = if cell.props.no_wrap {
                        i32::try_from(text.chars().count()).unwrap_or(i32::MAX)
                    } else {
                        1
                    };
                    let em = i32::from(props.size.unwrap_or(24)) * 10;
                    usable < units.saturating_mul(em)
                },
                Inline::Picture(pic) => pic.width > i64::from(usable) * 635,
                _ => false,
            }),
            Block::Table(_) => usable <= 0,
        });
        if cramped {
            return rec.degraded(Category::Tables, Location::Document, Reason::Approximated);
        }
    }
    Ok(())
}
