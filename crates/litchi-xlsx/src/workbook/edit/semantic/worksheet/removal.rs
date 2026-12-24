//! A removal-only transaction never has pending payload or style assignments.

use crate::workbook::{Commit, EditOptions};
use crate::{Address, Package, Result};

impl Package {
    /// Remove cell records by zero-based sheet position and address without
    /// shifting neighbors. Repeated and unstored cells are no-ops.
    ///
    /// # Errors
    /// Returns the worksheet, edit-policy and commit errors of [Self::edit_with_options].
    pub fn remove_cells(
        &self,
        cells: impl IntoIterator<Item = (usize, Address)>,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut edit = self.edit_with_options(options)?;
        let mut cells = cells.into_iter().peekable();
        while let Some(&(position, _)) = cells.peek() {
            let mut sheet = edit
                .sheet(position)?
                .ok_or_else(|| crate::error::invalid("missing worksheet for cell removal"))?;
            while let Some((_, at)) = cells.next_if(|(i, _)| *i == position) {
                sheet.remove_at::<false>(at)?;
            }
        }
        edit.commit()
    }
}
