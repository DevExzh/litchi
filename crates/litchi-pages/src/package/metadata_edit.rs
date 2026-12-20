//! Source-bound Pages document properties. Keep format-specific errors at
//! the public boundary and use the shared iWork sidecar transaction.

use std::fmt;
use std::sync::Arc;

use litchi_iwa_archive::metadata::{Error as SidecarError, Refusal as SidecarRefusal};
use litchi_iwa_archive::{SourceCatalog, package::PackageMetadataSidecars};
use thiserror::Error as ThisError;

use super::Package;

pub use litchi_core::edit::Diagnostics;

/// A finite resource governed while document properties are rewritten.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Encoded bytes of the rewritten properties sidecar.
    PropertiesBytes,
}

impl fmt::Display for LimitKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(match self {
            Self::PropertiesBytes => "properties bytes",
        })
    }
}

/// An error raised while staging or publishing document properties.
///
/// Diagnostics never carry the property values.
#[derive(Debug, Clone, Copy, PartialEq, Eq, ThisError)]
#[non_exhaustive]
pub enum Error {
    /// A well-formed request this route refuses; [`Refusal::kind`] classifies it.
    #[error(transparent)]
    Refused(Refusal),
    /// The existing properties sidecar cannot be read or rewritten.
    #[error("the Pages properties sidecar cannot be edited safely")]
    InvalidSource,
    /// A finite transaction resource ceiling was exceeded.
    #[error(
        "Pages document-properties {kind} limit exceeded: observed {observed}, maximum {maximum}"
    )]
    Limit {
        /// Resource category that exceeded its limit.
        kind: LimitKind,
        /// Observed or requested amount.
        observed: u64,
        /// Configured maximum.
        maximum: u64,
    },
    /// The reopened candidate did not reproduce the requested properties.
    #[error("the edited Pages document properties failed verification")]
    Verification,
    /// The patch does not belong to this exact immutable package artifact.
    #[error("the Pages document-properties patch does not match the exact source package")]
    PatchConflict,
}

/// A well-formed request this family's route refuses, classified by
/// [`Refusal::kind`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, ThisError)]
#[non_exhaustive]
pub enum Refusal {
    /// A value holds a NUL character, which a property list cannot carry.
    #[error("a Pages document property cannot contain a NUL character")]
    InvalidValue,
    /// A keyword holds `;` or `,`, or surrounding whitespace, which the
    /// one `Keywords` string cannot keep apart from its neighbours
    /// (`litchi_core::metadata::keywords::join`).
    #[error("a Pages keyword cannot be stored in the separated Keywords string")]
    InvalidKeyword,
}

impl Refusal {
    /// The shared refusal kind litchi-ops classifies this reason by.
    #[must_use]
    pub const fn kind(&self) -> litchi_core::edit::RefusalKind {
        use litchi_core::edit::RefusalKind;
        match self {
            Self::InvalidValue { .. } | Self::InvalidKeyword { .. } => RefusalKind::InvalidValue,
        }
    }
}

impl From<Refusal> for Error {
    fn from(refusal: Refusal) -> Self {
        Self::Refused(refusal)
    }
}

impl From<SidecarError> for Error {
    fn from(error: SidecarError) -> Self {
        match error {
            SidecarError::InvalidSource => Self::InvalidSource,
            SidecarError::Refused(SidecarRefusal::InvalidValue) => Refusal::InvalidValue.into(),
            SidecarError::Refused(SidecarRefusal::InvalidKeyword) => Refusal::InvalidKeyword.into(),
            SidecarError::Limit {
                observed, maximum, ..
            } => Self::Limit {
                kind: LimitKind::PropertiesBytes,
                observed,
                maximum,
            },
            SidecarError::PatchConflict => Self::PatchConflict,
            _ => Self::Verification,
        }
    }
}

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
