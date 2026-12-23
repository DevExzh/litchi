//! Cell character formatting in a source-bound spreadsheet transaction.

use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::runs::{self, Change};

impl Edit {
    /// Edit or insert a run in a cell at a zero-based row and column.
    /// Returns the zero-based position of the edited run.
    ///
    /// # Errors
    /// Refuses unsupported cell content, invalid positions or unsafe XML splices.
    pub fn edit_cell_run(
        &mut self,
        sheet: &str,
        at: (u32, u32),
        change: &Change,
    ) -> FamilyResult<usize> {
        let (bytes, index) = runs::edit(
            &self.candidate,
            self.package.content_xml(),
            self.package.styles_xml(),
            sheet,
            at,
            change,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family(
            "cell.rich-text",
            &format!("{sheet}!R{}C{}", at.0, at.1),
            bytes,
        )?;
        Ok(index)
    }

    /// Remove the text and cell style of a rich string at a zero-based position.
    ///
    /// # Errors
    /// Refuses non-text cells and invalid XML splices.
    pub fn remove_rich_cell(&mut self, sheet: &str, at: (u32, u32)) -> FamilyResult<()> {
        self.edit_cell_run(
            sheet,
            at,
            &Change {
                clear_cell: true,
                ..Change::default()
            },
        )
        .map(drop)
    }
}
