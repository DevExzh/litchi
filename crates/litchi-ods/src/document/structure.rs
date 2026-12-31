//! Structural edits of worksheet coordinates and database ranges.

use super::{Edit, FamilyResult};
use crate::advanced::sheet_features::layout::shift;

/// One logical column change. Indexes are zero based.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ColumnEdit {
    /// Insert a blank column before this index.
    Insert(u32),
    /// Remove the column at this index.
    Remove(u32),
    /// Reorder one column.
    Move {
        /// Original column.
        from: u32,
        /// Destination after detaching the column.
        to: u32,
    },
}

impl Edit {
    pub(super) fn input_results(
        &self,
        package: &crate::package::Archive,
        sheets: &[crate::Sheet],
        writes: &[shift::results::Input],
    ) -> litchi_core::Result<Option<crate::package::Archive>> {
        if writes.is_empty()
            || !package.content_xml().contains(":formula")
            || self.steps.is_empty()
                && self
                    .before
                    .workbook
                    .get()
                    .is_some_and(|book| shift::results::independent(book, sheets, writes))
        {
            return Ok(None);
        }
        shift::results::refresh(package, writes, None, self.before.limits.package_bytes)?
            .map(|bytes| {
                crate::package::Archive::from_bytes_with_xml_limits(bytes, self.before.xml_limits)
            })
            .transpose()
    }

    pub(super) fn sheet_results(
        &self,
        bytes: Vec<u8>,
        removed: Option<&str>,
    ) -> litchi_core::Result<Vec<u8>> {
        let xml = self.package.content_xml();
        if !xml.contains(":formula")
            || bytes == *self.candidate
            || self.steps.is_empty()
                && self
                    .before
                    .workbook
                    .get()
                    .is_some_and(|book| shift::results::stable_tabs(book, removed))
        {
            return Ok(bytes);
        }
        let after =
            crate::package::Archive::from_bytes_with_xml_limits(bytes, self.before.xml_limits)?;
        Ok(
            shift::results::refresh(&after, &[], Some(xml), self.before.limits.package_bytes)?
                .unwrap_or_else(|| after.into_bytes()),
        )
    }

    pub(super) fn stage_structure(
        &mut self,
        op: &str,
        target: &str,
        bytes: Vec<u8>,
    ) -> FamilyResult<()> {
        if self.stage(op, target, bytes)?
            && let Some(step) = self.steps.last()
        {
            for effect in &step.effects {
                // The effect list omits the manifest. Removing a picture also
                // splices out its file entry, keeping the producer's layout.
                if effect.starts_with("part:Pictures/") || effect.starts_with("part:media/") {
                    self.spliced_parts.insert("META-INF/manifest.xml".into());
                }
                if matches!(op, "sheet.rename" | "row.logical-batch" | "column.logical")
                    && let Some(path) = effect.strip_prefix("part:")
                    && path.ends_with("/content.xml")
                {
                    self.spliced_parts.insert(path.to_owned());
                }
                if let Some(
                    path
                    @ ("content.xml" | "styles.xml" | "settings.xml" | "META-INF/manifest.xml"),
                ) = effect.strip_prefix("part:")
                {
                    self.spliced_parts.insert(path.to_owned());
                }
            }
        }
        Ok(())
    }

    /// Shift columns and their database fields in one worksheet.
    ///
    /// # Errors
    /// Returns an error for an invalid index or a dependency that cannot be shifted.
    pub fn edit_logical_column(&mut self, sheet: &str, action: ColumnEdit) -> FamilyResult<()> {
        let bytes = shift::column(
            &self.rule_source(
                sheet,
                matches!(action, ColumnEdit::Insert(_))
                    .then_some(crate::advanced::sheet_features::maps::Insert::Column),
            )?,
            sheet,
            action,
            self.before.limits.package_bytes,
        )?;
        self.stage_structure("column.logical", sheet, bytes)
    }

    /// Rename a worksheet together with its database ranges.
    ///
    /// # Errors
    /// Returns an error for an invalid name or a dependency that cannot be retargeted.
    pub fn rename_sheet(&mut self, sheet: &str, name: &str) -> FamilyResult<()> {
        let bytes = crate::advanced::copy_sheet(
            &self.candidate,
            sheet,
            name,
            None,
            self.before.limits.package_bytes,
        )?;
        self.stage_structure("sheet.rename", sheet, self.sheet_results(bytes, None)?)
    }
}
