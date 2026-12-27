//! Recover the identity of a rejected package for structural validation only.

use super::{
    Format, Limits, Path, PreparedSource, archive_limits, bytes, read_stable_package_file,
    root_format,
};
use litchi_iwa_archive::unstable::{malformed_component, stored_document};

/// Recover the physical ZIP catalog for member diagnostics after projection
/// failed. Directory bundles cannot supply this catalog.
pub fn packaged_source(path: &Path) -> Option<PreparedSource> {
    let limits = Limits::default();
    let data = read_stable_package_file(path, limits).ok()?;
    PreparedSource::from_shared_bytes(data.into(), limits).ok()?
}

/// Identify an invalid IWA member or a damaged outer ZIP with a readable
/// document root. This never promotes a damaged source to an opened package.
pub fn damaged_package(path: &Path) -> Option<(Format, String)> {
    let limits = Limits::default();
    let data = read_stable_package_file(path, limits).ok()?;
    let archive = archive_limits(limits).ok()?;
    match bytes(&data, limits) {
        Ok(Some(format)) => Some((format, malformed_component(data, archive).ok()??)),
        Err(super::Error::Archive(_)) => {
            let root = stored_document(&data, archive)?;
            Some((root_format(root, limits).ok()??, "/".into()))
        },
        _ => None,
    }
}
