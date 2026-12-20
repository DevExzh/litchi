use std::sync::Arc;

use litchi_iwa_archive::{SourceCatalog, package::PackageMetadataSidecars};

use super::Package;

litchi_iwa_archive::document_metadata_editor!(source, read, reopen);

fn source(package: &Package) -> Result<&SourceCatalog, Error> {
    Ok(&package.state.source)
}

fn read(
    package: &Package,
    _: PackageMetadataSidecars<'_>,
) -> Result<(litchi_core::Metadata, bool), Error> {
    Ok((package.metadata(), false))
}

fn reopen(package: &Package, bytes: Arc<[u8]>) -> Result<Package, Error> {
    let source = package
        .state
        .source
        .reopen(bytes)
        .map_err(|_| Error::Verification)?;
    Package::from_source_catalog_with_semantic_limits(source, package.state.semantic_limits)
        .map_err(|_| Error::Verification)
}
