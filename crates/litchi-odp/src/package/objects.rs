//! Check embedded objects against the package index without opening their contents.
use super::{Presentation, SourceBackedPresentation};
use litchi_core::Result;
use litchi_odf_common::package::edit::is_chart;

impl Presentation {
    /// Does the manifest identify the object directory as a chart?
    #[doc(hidden)]
    pub fn is_chart(&self, directory: &str) -> Result<bool> {
        Ok(is_chart(
            self.owned_package().package()?.manifest(),
            directory,
        ))
    }
}

impl SourceBackedPresentation {
    /// Does the manifest identify the object directory as a chart?
    #[doc(hidden)]
    pub fn is_chart(&self, directory: &str) -> Result<bool> {
        Ok(is_chart(self.effective()?.package.manifest()?, directory))
    }
}
