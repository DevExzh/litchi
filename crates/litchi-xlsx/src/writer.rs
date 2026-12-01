//! XLSX package publication over the OPC-owned streaming writer.
//!
//! This layer deliberately contains no `SpreadsheetML` model. It is the narrow
//! publication boundary used by both [`crate::package::Package`] and the
//! immutable workbook snapshot, so serialization never falls back to a host
//! archive implementation or an archive-sized intermediate buffer.

use std::io::Write;
use std::path::Path;

use litchi_core::Durability;
use litchi_opc::{OpcPackage, PackageWriter};

use crate::error::Result;

#[path = "writer/shape.rs"]
#[allow(
    dead_code,
    reason = "the bounded writer remains an internal seam for incremental package serialization"
)]
pub mod shape;

/// Serialize a validated XLSX package into owned bytes.
pub(crate) fn to_bytes(package: &OpcPackage) -> Result<Vec<u8>> {
    Ok(PackageWriter::to_bytes(package)?)
}

/// Stream a validated XLSX package into a sequential sink.
pub(crate) fn write_to(package: &OpcPackage, writer: impl Write) -> Result<()> {
    Ok(PackageWriter::write_to(writer, package)?)
}

/// The audit every authored XML part passes before publication: the
/// audit's hard ceilings for part bytes, events, token and text bytes, and
/// the default nesting depth, which lie within what the reader accepts (a
/// part of up to 512 MiB nested 256 deep), so a workbook the reader takes can
/// be written back; `max_attributes` bounds the aggregate attribute count.
///
/// # Errors
///
/// Returns the audit's configuration error when `max_attributes` exceeds
/// [`crate::XML_ATTRIBUTE_CEILING`].
pub(crate) fn authored_xml_limits(
    max_attributes: usize,
) -> std::result::Result<xml_minifier::audit::Limits, xml_minifier::audit::ConfigError> {
    use xml_minifier::audit::{Limits, Resource};
    Ok(Limits::builder()
        .bytes(Limits::BYTE_CEILING)?
        .events(Limits::EVENT_CEILING)?
        .limit(Resource::TokenBytes, Limits::TOKEN_BYTE_CEILING)?
        .limit(Resource::TextBytes, Limits::TEXT_BYTE_CEILING)?
        .attributes(max_attributes)?
        .build())
}

pub(crate) fn write_to_with_xml_limits(
    package: &OpcPackage,
    writer: impl Write,
    limits: xml_minifier::audit::Limits,
) -> Result<()> {
    Ok(PackageWriter::write_to_with_xml_limits(
        writer, package, limits,
    )?)
}

/// Atomically publish a validated XLSX package to a filesystem path at a
/// caller-chosen durability level.
pub(crate) fn save(
    package: &OpcPackage,
    path: impl AsRef<Path>,
    durability: Durability,
) -> Result<()> {
    Ok(PackageWriter::write_with_durability(
        path, package, durability,
    )?)
}

/// Atomically publish already-encrypted managed-package bytes.
#[cfg(feature = "encryption")]
pub(crate) fn save_encrypted(bytes: &[u8], path: impl AsRef<Path>) -> Result<()> {
    litchi_opc::atomic::replace_with::<crate::Error>(path.as_ref(), |temporary| {
        temporary
            .write_all(bytes)
            .map_err(|source| crate::Error::Encryption(litchi_crypto::ooxml::Error::Io(source)))
    })
}
