//! Two-cell worksheet chart anchors and their inclusive cell ranges.
use litchi_sheet::{COLUMNS, ROWS};
use litchi_xlsx as xlsx;
use xlsx::builder::chart::Anchor;
use xlsx::drawing::edit::{COLUMN_EMU, ROW_EMU};

use super::{Code, Geometry, Placement, Result, Xlsx, invalid};
use crate::format::xlsx::{XlsxOwner, chart::error};

/// Resolve a chart range with the same inclusive cell bounds as pictures and shapes.
pub(in crate::format::xlsx) fn chart_anchor(anchor: String) -> Result<[u32; 4]> {
    let geometry = Geometry {
        anchor: Some(anchor),
        ..Geometry::default()
    };
    let Placement::TwoCell { from, to } = geometry.placement(None, [0; 4])? else {
        return Err(invalid("anchor", "the chart requires a two-cell anchor"));
    };
    Ok([from.col, from.row, to.col - from.col, to.row - from.row])
}

// The outer grid edges have no following cell. Use a full cell offset
// on the last marker, with the same units as other worksheet drawings.
pub(in crate::format::xlsx) fn chart_bounds(
    [x, y, width, height]: [u32; 4],
    ranged: bool,
) -> Result<Anchor> {
    let col = x.saturating_add(width);
    let row = y.saturating_add(height);
    if x >= COLUMNS || y >= ROWS || col > COLUMNS || row > ROWS {
        return Err(
            error(Code::OutOfRange, "the chart extends past the worksheet")
                .with_property_wire(if ranged { "anchor" } else { "width" }),
        );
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

impl Xlsx {
    /// The two-cell anchor of the chart at `index` on the worksheet at
    /// `sheet`, as OfficeCLI's cell geometry `[x, y, width, height]`; read
    /// only when a view or a geometry `set` needs it.
    pub(in crate::format::xlsx) fn sheet_chart_cells(
        &self,
        sheet: usize,
        index: usize,
    ) -> Result<Option<[u32; 4]>> {
        let anchor = self.0.owner.finish(|| {
            Ok(match &self.0.owner {
                XlsxOwner::Source(workbook) => match workbook.sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        worksheet.chart_anchor(index)?
                    },
                    _ => None,
                },
                XlsxOwner::Eager(package) => match package.workbook_ref().sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        package.chart_anchor(sheet, index)?
                    },
                    _ => None,
                },
            })
        })?;
        Ok(anchor.map(|anchor| {
            [
                anchor.from_col,
                anchor.from_row,
                anchor.to_col.saturating_sub(anchor.from_col)
                    + u32::from(anchor.to_col == COLUMNS - 1 && anchor.to_col_offset == COLUMN_EMU),
                anchor.to_row.saturating_sub(anchor.from_row)
                    + u32::from(anchor.to_row == ROWS - 1 && anchor.to_row_offset == ROW_EMU),
            ]
        }))
    }
}
