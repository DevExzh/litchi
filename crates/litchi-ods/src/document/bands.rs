//! Worksheet outlines and print titles.

use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::layout::bands;

impl Edit {
    /// Replace the row or column groups and print titles of one worksheet.
    ///
    /// # Errors
    /// Returns an error for invalid nesting, ambiguous markup or an invalid range.
    pub fn set_sheet_bands(
        &mut self,
        sheet: &str,
        rows: bool,
        bands: &bands::Bands,
    ) -> FamilyResult<()> {
        let bytes = bands::set(
            &self.candidate,
            sheet,
            rows,
            bands,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("sheet.layout", sheet, bytes)
    }
}
