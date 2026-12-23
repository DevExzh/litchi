//! Measure formatted XLSB cells on demand when fitting a column.

use super::super::{autofit::line_width, children::column_rect};
use super::{Grid, Result, Xlsb, date_1904};
use litchi_core::sheet::Cell as _;

impl Grid {
    pub(in crate::format::xlsb) fn fitted_width(&self, file: &Xlsb, index: u32) -> Result<usize> {
        let date_1904 = date_1904(file);
        let mut width = 0;
        // Consecutive cells in a column commonly share their XF.
        let mut last_id = None;
        let mut style = None;
        for (_, cell) in self.cells(column_rect(index)?)? {
            if last_id != Some(cell.style_id()) {
                style = self.handle.style_for_cell(cell)?;
                last_id = Some(cell.style_id());
            }
            let code = style.as_ref().map_or("General", |s| s.display_code());
            width = width.max(line_width(cell.value(), code, date_1904));
            if width == 253 {
                break;
            }
        }
        Ok(width)
    }
}
