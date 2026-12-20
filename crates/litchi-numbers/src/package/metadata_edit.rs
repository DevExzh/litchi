use std::sync::Arc;

use litchi_iwa_archive::SourceCatalog;

use super::Package;

pub use litchi_core::edit::Diagnostics;
litchi_iwa_archive::document_metadata_errors!("Numbers");

/// An edit staged against one immutable package.
pub struct Edit<'a> {
    package: &'a Package,
    changes: litchi_iwa_archive::metadata::Changes,
}

/// An exact-source reversible document-properties patch.
#[derive(Clone, PartialEq, Eq)]
pub struct Patch {
    source: litchi_iwa_archive::package::SharedBytes,
    target: litchi_iwa_archive::package::SharedBytes,
}

/// The verified package, its patch and diagnostics.
pub type Commit = litchi_core::edit::Commit<Package, Patch>;

litchi_iwa_archive::document_metadata_editor!();

fn source(package: &Package) -> Result<&SourceCatalog, Error> {
    package
        .state
        .components
        .physical()
        .ok_or(Error::InvalidSource)
}

fn read(package: &Package) -> Result<(litchi_core::Metadata, bool), Error> {
    let sidecars = litchi_iwa_archive::metadata::sidecars(source(package)?)?;
    let metadata = super::metadata_from_sidecars(
        sidecars.properties_plist().map(|entry| entry.data()),
        sidecars
            .build_version_history_plist()
            .map(|entry| entry.data()),
        sidecars.document_identifier().map(|entry| entry.data()),
    )
    .map_err(|error| match error {
        super::Error::SemanticLimit {
            kind: super::SemanticLimitKind::TextBytes,
            observed,
            maximum: super::MAX_METADATA_SCALAR_BYTES,
            ..
        } => Error::Limit {
            kind: LimitKind::PropertyValueBytes,
            observed: u64::try_from(observed).unwrap_or(u64::MAX),
            maximum: super::MAX_METADATA_SCALAR_BYTES as u64,
        },
        _ => Error::InvalidSource,
    })?;
    Ok((metadata, false))
}

fn reopen(package: &Package, bytes: Arc<[u8]>) -> Result<Package, Error> {
    package
        .reopen_candidate(bytes)
        .map_err(|_| Error::Verification)
}
