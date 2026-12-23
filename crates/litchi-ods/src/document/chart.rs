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
