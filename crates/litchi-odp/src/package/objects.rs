//! Check embedded objects against the package index without opening their contents.
use super::{Presentation, SourceBackedPresentation};
use litchi_core::Result;
use litchi_odf_common::package::edit::is_chart;

impl Presentation {
    /// Declared plaintext size before loading a package member.
    #[doc(hidden)]
    pub fn member_size(&self, path: &str) -> Result<Option<u64>> {
        self.owned_package()
            .package()?
            .member_materialized_size(path)
    }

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
    /// Declared plaintext size before loading a package member.
    #[doc(hidden)]
    pub fn member_size(&self, path: &str) -> Result<Option<u64>> {
        self.effective()?.package.member_materialized_size(path)
    }

    /// Does the manifest identify the object directory as a chart?
    #[doc(hidden)]
    pub fn is_chart(&self, directory: &str) -> Result<bool> {
        Ok(is_chart(self.effective()?.package.manifest()?, directory))
    }
}
