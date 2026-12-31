//! Embedded payload metadata without inflating a file or its preview.
use super::{Document, SourceBackedDocument};
use litchi_core::Result;
use litchi_odf_common::core::Manifest;

fn metadata(manifest: &Manifest, path: &str, size: Option<u64>) -> Option<(String, Option<u64>)> {
    let media = if size.is_some() {
        manifest.get_media_type(path).unwrap_or_default()
    } else {
        manifest.get_media_type(&format!("{path}/"))?
    };
    Some((media.to_owned(), size))
}

impl Document {
    #[doc(hidden)]
    pub fn object_metadata(&self, path: &str) -> Result<Option<(String, Option<u64>)>> {
        let package = self.transaction_package().package()?;
        Ok(metadata(
            package.manifest(),
            path,
            package.member_materialized_size(path)?,
        ))
    }
}

impl SourceBackedDocument {
    #[doc(hidden)]
    pub fn object_metadata(&self, path: &str) -> Result<Option<(String, Option<u64>)>> {
        self.check_source()?;
        Ok(metadata(
            self.package.manifest()?,
            path,
            self.package.member_materialized_size(path)?,
        ))
    }
}
