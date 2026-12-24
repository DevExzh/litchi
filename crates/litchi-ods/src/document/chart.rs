//! Publication of a single embedded chart edit.

use super::{Edit, FamilyResult, validate_resource_path, validate_resource_size};
use crate::advanced::sheet_features::{
    charts::{self, Frame},
    splice_sheet,
};
use litchi_odf_common::{core::OwnedPackage, package::edit};

impl Edit {
    /// Replace one manifest-listed chart content part without rewriting the host.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid chart, unsafe path, resource limit or
    /// package that cannot preserve all untouched members.
    pub fn replace_chart_content(&mut self, path: &str, xml: &str) -> FamilyResult<()> {
        validate_resource_path(path)?;
        validate_resource_size(xml.len(), self.before.limits)?;
        let bytes =
            edit::replace_chart_content(self.package.package(), path, xml, self.before.xml_limits)?;
        self.stage_family("chart.edit", path, bytes).map(|_| ())
    }
    /// Append charts to one sheet in a single package transaction.
    ///
    /// # Errors
    /// Returns an error if any chart or its frame cannot be published.
    pub fn append_sheet_charts(&mut self, sheet: &str, frames: &[Frame]) -> FamilyResult<()> {
        let parts: Vec<_> = frames.iter().map(|frame| frame.xml.as_str()).collect();
        let (source, paths) =
            edit::append_charts(self.package.package(), &parts, self.before.xml_limits)?;
        let splice = charts::append(self.package.content_xml(), sheet, frames, &paths)?;
        let bytes = splice_sheet(&source, vec![splice], self.before.limits.package_bytes)?;
        self.stage_frames(sheet, bytes)
    }

    /// Remove one occurrence of a chart part and its unshared resources.
    ///
    /// # Errors
    /// Returns an error for a missing object or an unsafe frame or package edit.
    pub fn remove_sheet_chart(
        &mut self,
        sheet: &str,
        path: &str,
        occurrence: usize,
    ) -> FamilyResult<()> {
        let (splice, preview) =
            charts::remove(self.package.content_xml(), sheet, Some(path), occurrence)?;
        let bytes = splice_sheet(
            &self.candidate,
            vec![splice],
            self.before.limits.package_bytes,
        )?;
        let bytes = edit::remove_chart_parts(
            &OwnedPackage::from_bytes(bytes)?,
            &[(path.to_owned(), preview)],
        )?;
        self.stage_frames(sheet, bytes)
    }

    fn stage_frames(&mut self, sheet: &str, bytes: Vec<u8>) -> FamilyResult<()> {
        self.stage_spliced_family("chart.edit", sheet, bytes)?;
        self.spliced_parts.insert("META-INF/manifest.xml".into());
        Ok(())
    }
}
