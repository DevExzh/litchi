//! Source-checked snapshot transactions for typed DOC tracked revisions.
//!
//! The transaction layer owns the complete DOC source artifact while the
//! package layer continues to own the Word FIB, piece, FKP, PLC, and SPRM
//! rewrites. Keeping these layers separate makes the public facade semantic:
//! callers edit revision metadata and ranges, not CFB streams or FKP pages.

#![allow(
    dead_code,
    reason = "the record-level revision API is driven by the package family and unit tests; each uses a subset"
)]

mod commit;
mod edit;
mod patch;
mod snapshot;

pub(crate) use commit::Commit;
pub(crate) use edit::Transaction;
pub(crate) use patch::Patch;
pub(crate) use snapshot::Snapshot;

use crate::package::Error as PackageError;

/// Errors produced by a staged tracked-revision edit or source-checked patch.
#[derive(Debug)]
pub enum Error {
    /// The candidate violates a DOC, CFB, resource, or SPRM invariant.
    Invalid(PackageError),
    /// A patch was applied to a snapshot other than its exact source.
    Conflict,
    /// A well-formed request the editor refuses, classified by kind.
    Refused(litchi_core::edit::Refusal),
}

/// The refusal for a tracked text edit the editor cannot carry through.
const UNSHIFTABLE_CP_TABLE_REFUSAL: litchi_core::edit::Refusal = litchi_core::edit::Refusal::new(
    litchi_core::edit::RefusalKind::UnsupportedContent,
    "tracked text edit",
    "the document has a CP-indexed table whose positions the editor cannot shift",
);

/// The transaction error for a failed editor operation: an edit refused for
/// a table it cannot shift is a refusal, everything else invalid.
fn editor_error(error: PackageError) -> Error {
    match error {
        PackageError::UnsupportedStructure(
            crate::package::UnsupportedStructure::UnshiftableCpTable,
        ) => Error::Refused(UNSHIFTABLE_CP_TABLE_REFUSAL),
        error => Error::Invalid(error),
    }
}

impl std::fmt::Display for Error {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Invalid(error) => error.fmt(formatter),
            Self::Conflict => formatter.write_str("tracked-revision transaction source conflict"),
            Self::Refused(refusal) => refusal.fmt(formatter),
        }
    }
}

impl std::error::Error for Error {}

impl From<PackageError> for Error {
    fn from(error: PackageError) -> Self {
        Self::Invalid(error)
    }
}

type Result<T> = std::result::Result<T, Error>;
