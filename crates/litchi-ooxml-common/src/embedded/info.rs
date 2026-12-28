//! Content type and uncompressed byte length of a referenced package part.

use litchi_opc::{OpcPackage, PackURI, PreparedTopology, Result, SourceBackedPackage};

/// Read a part's content type and byte length without decoding its payload.
/// A missing part has no metadata.
///
/// # Errors
/// Returns an error if the package cannot supply the retained length.
pub fn part_info(package: &OpcPackage, name: &PackURI) -> Result<Option<(String, u64)>> {
    let Some(part) = package.part_metadata(name) else {
        return Ok(None);
    };
    Ok(Some((
        part.content_type().to_owned(),
        part.payload_len()? as u64,
    )))
}

/// Read the same facts as [`part_info`] from a source-backed package.
///
/// # Errors
/// Returns an error if the declared size is unavailable or the source changed.
pub fn source_part_info(
    package: &SourceBackedPackage,
    name: &PackURI,
) -> Result<Option<(String, u64)>> {
    let part = match package.part(name) {
        Ok(part) => part,
        Err(litchi_opc::OpcError::PartNotFound(_)) => return Ok(None),
        Err(error) => return Err(error),
    };
    Ok(Some((
        part.content_type().to_owned(),
        part.declared_uncompressed_size()?,
    )))
}

/// Read the same facts as [`part_info`] from a prepared revision.
///
/// # Errors
/// Returns an error if the declared size is unavailable or the source changed.
pub fn prepared_part_info(
    package: &PreparedTopology,
    name: &PackURI,
) -> Result<Option<(String, u64)>> {
    let part = match package.part(name) {
        Ok(part) => part,
        Err(litchi_opc::OpcError::PartNotFound(_)) => return Ok(None),
        Err(error) => return Err(error),
    };
    Ok(Some((
        part.content_type().to_owned(),
        part.declared_uncompressed_size()?,
    )))
}
