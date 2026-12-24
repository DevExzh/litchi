use buffa::DecodeOptions as BuffaDecodeOptions;
use core::fmt;

use super::SHA1_DIGEST_BYTES;

/// Finite limits for one PackageMetadata media scan and rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    pub(super) max_message_bytes: usize,
    pub(super) max_output_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_components: usize,
    pub(super) max_data_records: usize,
    pub(super) max_owners: usize,
    pub(super) max_digest_bytes: usize,
    pub(super) max_name_bytes: usize,
    pub(super) max_depth: u32,
}

impl DecodeOptions {
    /// Construct explicit byte, field, work, topology, text, and nesting
    /// limits.  All limits are operation-local and are checked before any
    /// output allocation.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_components: usize,
        max_data_records: usize,
        max_owners: usize,
        max_digest_bytes: usize,
        max_name_bytes: usize,
        max_depth: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_output_bytes: max_message_bytes,
            max_fields,
            max_work_bytes,
            max_components,
            max_data_records,
            max_owners,
            max_digest_bytes,
            max_name_bytes,
            max_depth,
        }
    }

    /// Build a bounded policy sized for one already-borrowed source payload.
    /// The work allowance includes sequential validation, identity sorting,
    /// sizing, emission, and candidate verification passes.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        let fields = bytes.saturating_mul(8).max(1);
        Self::new(
            bytes,
            fields,
            bytes.saturating_mul(64).max(1),
            fields,
            fields,
            fields,
            SHA1_DIGEST_BYTES,
            4096,
            16,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).max(1))
    }

    #[must_use]
    pub const fn max_message_bytes(self) -> usize {
        self.max_message_bytes
    }
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn max_components(self) -> usize {
        self.max_components
    }
    #[must_use]
    pub const fn with_max_components(mut self, maximum: usize) -> Self {
        self.max_components = maximum;
        self
    }
    #[must_use]
    pub const fn max_data_records(self) -> usize {
        self.max_data_records
    }
    #[must_use]
    pub const fn with_max_data_records(mut self, maximum: usize) -> Self {
        self.max_data_records = maximum;
        self
    }
    #[must_use]
    pub const fn max_owners(self) -> usize {
        self.max_owners
    }
    #[must_use]
    pub const fn with_max_owners(mut self, maximum: usize) -> Self {
        self.max_owners = maximum;
        self
    }
    #[must_use]
    pub const fn max_digest_bytes(self) -> usize {
        self.max_digest_bytes
    }
    #[must_use]
    pub const fn max_name_bytes(self) -> usize {
        self.max_name_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    pub(super) fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            // The projection below contains borrowed scalar fields only;
            // repeated PackageMetadata records remain in the handwritten
            // streaming scanner.  The build script pins the generated
            // projection, so a schema change that adds a generated repeated
            // view fails the build; the allowance only covers the lazy
            // view's deferred fragment slots.
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.max_depth)
    }
}

/// Resource classification for a strict media scan.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source or nested message bytes exceed the configured ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Wire fields visited exceed the configured ceiling.
    Fields { observed: usize, maximum: usize },
    /// Strict plus Buffa work exceeds the configured ceiling.
    Work { observed: usize, maximum: usize },
    /// Candidate output bytes exceed the configured output ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Component records exceed the configured ceiling.
    Components { observed: usize, maximum: usize },
    /// DataInfo records exceed the configured ceiling.
    DataRecords { observed: usize, maximum: usize },
    /// Component owner records exceed the configured ceiling.
    Owners { observed: usize, maximum: usize },
    /// One digest exceeds the configured ceiling.
    DigestBytes { observed: usize, maximum: usize },
    /// One filename exceeds the configured ceiling.
    NameBytes { observed: usize, maximum: usize },
    /// Configured or observed nesting exceeds the finite ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Strict media metadata scan failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeError {
    pub(super) limit: Option<DecodeLimit>,
    pub(super) reason: Option<InvalidReason>,
}

impl DecodeError {
    /// Construct a content-free invalid-source error for a strict adapter
    /// visitor that cannot retain a richer parser diagnostic.
    #[doc(hidden)]
    #[must_use]
    pub const fn invalid_for_adapter() -> Self {
        Self::invalid(InvalidReason::Verification)
    }

    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        self.limit
    }

    #[must_use]
    pub const fn invalid_reason(self) -> Option<InvalidReason> {
        self.reason
    }

    pub(super) const fn limited(limit: DecodeLimit) -> Self {
        Self {
            limit: Some(limit),
            reason: None,
        }
    }

    pub(super) const fn invalid(reason: InvalidReason) -> Self {
        Self {
            limit: None,
            reason: Some(reason),
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid PackageMetadata media records")
    }
}

impl std::error::Error for DecodeError {}

/// Content-free semantic refusal from the strict media scanner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum InvalidReason {
    MalformedWire,
    MissingRequiredField,
    DuplicateField,
    InvalidIdentifier,
    InvalidDigest,
    InvalidName,
    UnknownSelectedRecord,
    DuplicateDataInfo,
    DuplicateComponent,
    DuplicateOwner,
    ComponentNotFound,
    ComponentAmbiguous,
    VersionedComponent,
    DataInfoNotFound,
    /// The selected DataInfo did not match one of the caller-provided
    /// compare-and-set content witnesses.
    DataInfoContentMismatch,
    DataInfoReferenced,
    DataInfoMetadataMapDependency,
    OwnerNotFound,
    DuplicateOperation,
    ConflictingOperation,
    ExistingDataCollision,
    ExistingOwnerCollision,
    UnsupportedField,
    Verification,
}
