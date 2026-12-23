//! Spreadsheet drawing formatting transactions.
use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::drawing::{self, Assignment};

impl Edit {
    /// Format distinct shapes and pictures on one sheet in a single publication.
    ///
    /// # Errors
    /// Returns an error for missing drawings, overlapping changes or a failed splice.
    pub fn format_sheet_drawings(
        &mut self,
        sheet: &str,
        changes: &[Assignment],
    ) -> FamilyResult<()> {
        let bytes = drawing::apply(
            &self.candidate,
            sheet,
            changes,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing.format", sheet, bytes)
    }
}
