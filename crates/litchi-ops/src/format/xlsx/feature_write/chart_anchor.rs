//! The place of a worksheet chart.
use litchi_xlsx as xlsx;

use super::{Result, Xlsx};
use crate::format::workbook::chart::anchor_cells;
use crate::format::xlsx::XlsxOwner;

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
        Ok(anchor.as_ref().map(anchor_cells))
    }
}
