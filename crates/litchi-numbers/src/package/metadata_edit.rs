use std::sync::Arc;

use litchi_iwa_archive::{SourceCatalog, package::PackageMetadataSidecars};

use super::Package;

litchi_iwa_archive::document_metadata_editor!(source, read, reopen);

fn source(package: &Package) -> Result<&SourceCatalog, Error> {
    package
        .state
        .components
        .physical()
        .ok_or(Error::InvalidSource)
}

fn read(
    _: &Package,
    sidecars: PackageMetadataSidecars<'_>,
) -> Result<(litchi_core::Metadata, bool), Error> {
    let metadata = super::metadata_from_sidecars(
        sidecars.properties_plist().map(|entry| entry.data()),
        sidecars
            .build_version_history_plist()
            .map(|entry| entry.data()),
        sidecars.document_identifier().map(|entry| entry.data()),
    )
    .map_err(|_| Error::InvalidSource)?;
    Ok((metadata, false))
}

fn reopen(package: &Package, bytes: Arc<[u8]>) -> Result<Package, Error> {
    package
        .reopen_candidate(bytes)
        .map_err(|_| Error::Verification)
}
