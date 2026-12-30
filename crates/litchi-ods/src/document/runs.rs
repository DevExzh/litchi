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
        let bytes = if (change.clear_cell || change.text.is_some())
            && self.package.content_xml().contains(":formula")
            && bytes != *self.candidate
        {
            use crate::advanced::sheet_features::layout::shift::results;
            let after =
                crate::package::Archive::from_bytes_with_xml_limits(bytes, self.before.xml_limits)?;
            let sheets = after.sheets_with_xml_limits(self.before.xml_limits)?;
            let tab = sheets.iter().position(|s| s.name == sheet).ok_or_else(|| {
                litchi_core::Error::InvalidFormat("missing edited worksheet".into())
            })?;
            let input = results::Input {
                sheet: tab,
                at: [at.0, at.1],
                formula: false,
                order: 0,
                supplied: false,
            };
            results::refresh(&after, &[input], None, self.before.limits.package_bytes)?
                .unwrap_or_else(|| after.into_bytes())
        } else {
            bytes
        };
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
