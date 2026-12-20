use std::sync::Arc;

use litchi_iwa_archive::{SourceCatalog, package::PackageMetadataSidecars};

use super::Package;

pub use litchi_core::edit::Diagnostics;
pub use litchi_iwa_archive::metadata::{Error, LimitKind, Refusal};

/// An edit staged against one immutable package.
#[derive(Debug)]
pub struct Edit<'a> {
    package: &'a Package,
    changes: litchi_iwa_archive::metadata::Changes,
}

/// An exact-source reversible document-properties patch.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Patch {
    source: litchi_iwa_archive::package::SharedBytes,
    target: litchi_iwa_archive::package::SharedBytes,
}

/// The verified package, its patch and diagnostics.
pub type Commit = litchi_core::edit::Commit<Package, Patch>;

litchi_iwa_archive::document_metadata_editor!(source, read, reopen);

fn source(package: &Package) -> Result<&SourceCatalog, Error> {
    match &package.state.source {
        super::PhysicalSource::Package(source) => Ok(source),
        super::PhysicalSource::Semantic(_) => Err(Error::InvalidSource),
    }
}

fn read(
    package: &Package,
    sidecars: PackageMetadataSidecars<'_>,
) -> Result<(litchi_core::Metadata, bool), Error> {
    let mut metadata = package
        .metadata()
        .ok()
        .flatten()
        .ok_or(Error::InvalidSource)?;
    let show = package.show().map_err(|_| Error::InvalidSource)?;
    if let Some(entry) = sidecars.document_identifier() {
        let identifier = std::str::from_utf8(entry.data())
            .map_err(|_| Error::InvalidSource)?
            .trim();
        if identifier.is_empty() {
            return Err(Error::InvalidSource);
        }
        metadata.identifier = Some(identifier.to_owned());
    }
    if let Some(entry) = sidecars.build_version_history_plist() {
        if !matches!(
            plist::Value::from_reader(std::io::Cursor::new(entry.data())),
            Ok(plist::Value::Array(_))
        ) {
            return Err(Error::InvalidSource);
        }
    }
    Ok((metadata, show.title().is_some()))
}

fn reopen(package: &Package, bytes: Arc<[u8]>) -> Result<Package, Error> {
    let catalog = source(package)?
        .reopen(bytes)
        .map_err(|_| Error::Verification)?;
    Package::from_source_catalog(catalog, package.state.options).map_err(|_| Error::Verification)
}
