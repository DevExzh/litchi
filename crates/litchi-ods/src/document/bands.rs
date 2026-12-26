//! Worksheet outlines and print titles.

use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::layout::{bands, titles};
use std::ops::Range;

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

    /// Set the sheet-local print title name used by Excel. Both bands are
    /// zero-based with an exclusive end. Passing neither clears the name.
    ///
    /// # Errors
    /// Returns an error for invalid ranges or an ambiguous definition.
    pub fn set_sheet_print_title_name(
        &mut self,
        sheet: &str,
        columns: Option<&Range<u32>>,
        rows: Option<&Range<u32>>,
    ) -> FamilyResult<()> {
        if let Some(bytes) = titles::set(
            &self.candidate,
            sheet,
            columns,
            rows,
            self.before.limits.package_bytes,
        )? {
            self.stage_spliced_family("sheet.layout", sheet, bytes)?;
        }
        Ok(())
    }
}
