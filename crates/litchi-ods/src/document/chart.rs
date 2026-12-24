//! Publication of a single embedded chart edit.

use super::{Edit, FamilyResult, validate_resource_path, validate_resource_size};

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
        let bytes = litchi_odf_common::package::edit::replace_chart_content(
            self.package.package(),
            path,
            xml,
            self.before.xml_limits,
        )?;
        self.stage_family("chart.edit", path, bytes).map(|_| ())
    }
}

use crate::advanced::sheet_features::{
    charts::{self, Frame},
    splice_sheet,
};
use litchi_odf_common::{core::OwnedPackage, package::edit};
impl Edit {
    /// Append charts to one sheet in a single package transaction.
    ///
    /// # Errors
    /// Returns an error if any chart or its frame cannot be published.
    pub fn append_sheet_charts(
        &mut self,
        sheet: &str,
        frames: &[Frame],
    ) -> Result<(), litchi_odf_common::Error> {
        let parts: Vec<_> = frames.iter().map(|frame| frame.xml.as_str()).collect();
        let (source, paths) =
            edit::append_charts(self.package.package(), &parts, self.before.xml_limits)?;
        let splice = charts::append(self.package.content_xml(), sheet, frames, &paths)?;
        let bytes = splice_sheet(&source, vec![splice], self.before.limits.package_bytes)?;
        self.stage_spliced_family("chart.add", sheet, bytes)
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
    ) -> Result<(), litchi_odf_common::Error> {
        let (splice, preview) =
            charts::remove(self.package.content_xml(), sheet, Some(path), occurrence)?;
        let bytes = splice_sheet(
            &self.candidate,
            vec![splice],
            self.before.limits.package_bytes,
        )?;
        let bytes =
            edit::remove_chart_parts(&OwnedPackage::from_bytes(bytes)?, path, preview.as_deref())?;
        self.stage_spliced_family("chart.remove", sheet, bytes)
    }
}
