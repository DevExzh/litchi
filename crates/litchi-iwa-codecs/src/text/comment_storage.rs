//! Strict borrowed Numbers `TSD.CommentStorageArchive` ingress.
//!
//! The handwritten wire pass is the authority for canonical protobuf
//! validation, aggregate resource limits, and source-order reply streaming.
//! A private Buffa lazy projection is forced only for parity on the selected
//! scalar and singular nested values; it contains no generated reply vector.
//! Every borrowed value points into the caller-owned payload, which remains
//! the only preservation representation.

use core::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
use read::{canonical_bool, canonical_int32, encoded_varint_len};
pub use read::{
    decode_comment_storage_archive, decode_comment_storage_archive_with_report,
    decode_comment_storage_archive_with_visitor, decode_comment_storage_with_visitor,
    decode_reference, visit_comment_storage_replies,
};

mod rewrite;
pub use rewrite::{
    CommentStorageLeaf, CommentStorageLeafRewrite, CommentStorageLeafTextRewrite,
    CommentStorageLeafWrite, CommentStorageReplyRewrite, CommentStorageTextRewrite,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport,
};
use rewrite::{
    check_rewrite_limits, ensure_leaf_report_limits, ensure_rewrite_requirements_limits,
};

mod scan;
use scan::{
    RawField, RawReferenceFacts, RawScanSummary, RewriteScanBudget, next_raw_field,
    scan_comment_storage_raw, validate_raw_reference, validate_raw_uuid,
};

mod replies;
use replies::append_varint;
pub use replies::{PreparedCommentStorageReplyRewrite, prepare_comment_storage_reply_rewrite};

mod leaf;
#[cfg(test)]
use leaf::emit_comment_storage_leaf;
pub use leaf::{
    PreparedCommentStorageLeaf, PreparedCommentStorageLeafRewrite,
    PreparedCommentStorageLeafTextRewrite, PreparedCommentStorageLeafWrite,
    PreparedCommentStorageTextRewrite, PreparedCommentStorageWrite, canonical_comment_storage_leaf,
    canonical_comment_storage_leaf_from_values, comment_storage_fingerprint,
    comment_storage_source_fingerprint, prepare_comment_storage_leaf_text_rewrite,
    prepare_comment_storage_leaf_text_rewrite_with_fingerprint, prepare_comment_storage_leaf_write,
    prepare_comment_storage_text_rewrite, rewrite_comment_storage_leaf,
    rewrite_comment_storage_leaf_text, rewrite_comment_storage_text,
};
use leaf::{canonical_bytes_field_len, canonical_varint_field_len};

#[doc(hidden)]
pub mod lifecycle;

const TEXT_FIELD: u32 = 1;
const CREATION_DATE_FIELD: u32 = 2;
const AUTHOR_FIELD: u32 = 3;
const REPLIES_FIELD: u32 = 4;
const STORAGE_UUID_FIELD: u32 = 5;
const DATE_SECONDS_FIELD: u32 = 1;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const UUID_LOWER_FIELD: u32 = 1;
const UUID_UPPER_FIELD: u32 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite aggregate policy for one comment-storage payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_references: usize,
    max_text_bytes: usize,
}

impl DecodeOptions {
    /// Construct an explicit bytes/fields/work/nesting/reference/text policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
            max_text_bytes,
        }
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Exact aggregate consumption for one successful strict decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    replies: usize,
    reference_bytes: usize,
    text_bytes: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Repeated `TSD.CommentStorageArchive.replies` occurrences.
    ///
    /// This is deliberately separate from [`Self::references`], which also
    /// includes the optional `author` reference. Keeping the cardinalities
    /// distinct lets host adapters verify that a streaming visitor observed
    /// every reply without mistaking the author for a reply.
    #[must_use]
    pub const fn replies(self) -> usize {
        self.replies
    }

    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    #[must_use]
    pub const fn reply_references(self) -> usize {
        self.replies
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    Bytes {
        observed: usize,
        maximum: usize,
    },
    /// Candidate output bytes exceeded the prepared execution ceiling.
    OutputBytes {
        observed: usize,
        maximum: usize,
    },
    References {
        observed: usize,
        maximum: usize,
    },
    /// Repeated `replies` occurrences exceeded the prepared execution ceiling.
    Replies {
        observed: usize,
        maximum: usize,
    },
    /// Bytes in reference envelopes exceeded the prepared execution ceiling.
    ReferenceBytes {
        observed: usize,
        maximum: usize,
    },
    Text {
        observed: usize,
        maximum: usize,
    },
    Fields {
        observed: usize,
        maximum: usize,
    },
    Work {
        observed: usize,
        maximum: usize,
    },
    Nesting {
        observed: u32,
        maximum: u32,
    },
    /// The prepared operation required more logical allocations than allowed.
    Allocations {
        observed: usize,
        maximum: usize,
    },
    /// Temporary rewrite scratch exceeded the prepared execution ceiling.
    Scratch {
        observed: usize,
        maximum: usize,
    },
    /// Retained candidate bytes exceeded the prepared execution ceiling.
    Retained {
        observed: usize,
        maximum: usize,
    },
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(DecodeLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    InvalidUtf8(&'static str),
    Invalid,
}

/// Strict raw-wire or private Buffa parity failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

impl DecodeError {
    const fn invalid() -> Self {
        Self {
            kind: DecodeErrorKind::Invalid,
        }
    }

    const fn resource(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Resource(limit),
        }
    }

    const fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field),
        }
    }

    const fn duplicate(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn utf8(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidUtf8(field),
        }
    }

    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        if let DecodeErrorKind::Resource(limit) = self.kind {
            Some(limit)
        } else {
            None
        }
    }

    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        if let DecodeErrorKind::MissingRequired(field) = self.kind {
            Some(field)
        } else {
            None
        }
    }

    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        if let DecodeErrorKind::DuplicateSingular(field) = self.kind {
            Some(field)
        } else {
            None
        }
    }

    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        if let DecodeErrorKind::NonCanonical(reason) = self.kind {
            Some(reason)
        } else {
            None
        }
    }

    #[must_use]
    pub const fn invalid_utf8_field(&self) -> Option<&'static str> {
        if let DecodeErrorKind::InvalidUtf8(field) = self.kind {
            Some(field)
        } else {
            None
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(DecodeLimit::Bytes { .. }) => {
                formatter.write_str("Numbers comment-storage byte limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::OutputBytes { .. }) => {
                formatter.write_str("Numbers comment-storage output-byte limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::References { .. }) => {
                formatter.write_str("Numbers comment-storage reference limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Replies { .. }) => {
                formatter.write_str("Numbers comment-storage reply limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::ReferenceBytes { .. }) => {
                formatter.write_str("Numbers comment-storage reference-byte limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Text { .. }) => {
                formatter.write_str("Numbers comment-storage text limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Fields { .. }) => {
                formatter.write_str("Numbers comment-storage field limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Work { .. }) => {
                formatter.write_str("Numbers comment-storage work limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Nesting { .. }) => {
                formatter.write_str("Numbers comment-storage nesting limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Allocations { .. }) => {
                formatter.write_str("Numbers comment-storage allocation limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Scratch { .. }) => {
                formatter.write_str("Numbers comment-storage scratch limit exceeded")
            },
            DecodeErrorKind::Resource(DecodeLimit::Retained { .. }) => {
                formatter.write_str("Numbers comment-storage retained-byte limit exceeded")
            },
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::InvalidUtf8(field) => {
                write!(formatter, "{field} is invalid UTF-8")
            },
            DecodeErrorKind::Invalid => {
                formatter.write_str("invalid Numbers comment-storage payload")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge => Self::resource(DecodeLimit::Bytes {
                observed: 0,
                maximum: 0,
            }),
            buffa::DecodeError::RecursionLimitExceeded => Self::resource(DecodeLimit::Nesting {
                observed: 0,
                maximum: 0,
            }),
            error => Self {
                kind: DecodeErrorKind::Wire(error),
            },
        }
    }
}

/// Presence-preserving IEEE-754 date scalar.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DateSnapshot {
    seconds_bits: u64,
}

impl DateSnapshot {
    #[must_use]
    pub const fn from_bits(seconds_bits: u64) -> Self {
        Self { seconds_bits }
    }

    #[must_use]
    pub const fn seconds_bits(self) -> u64 {
        self.seconds_bits
    }

    #[must_use]
    pub const fn seconds(self) -> f64 {
        f64::from_bits(self.seconds_bits)
    }
}

/// Generated-free scalar projection of one canonical `TSP.Reference`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl ReferenceSnapshot {
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// Generated-free scalar projection of one canonical `TSP.UUID`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct UuidSnapshot {
    lower: u64,
    upper: u64,
}

impl UuidSnapshot {
    #[must_use]
    pub const fn from_parts(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// One source-ordered repeated reply reference.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ReferenceRecord<'source> {
    raw: &'source [u8],
    reference: ReferenceSnapshot,
}

impl<'source> ReferenceRecord<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }

    #[must_use]
    pub const fn reference(self) -> ReferenceSnapshot {
        self.reference
    }

    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.reference.identifier()
    }
}

impl fmt::Debug for ReferenceRecord<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ReferenceRecord")
            .field("raw", &"<borrowed>")
            .field("reference", &self.reference)
            .finish()
    }
}

/// Borrowed scalar and singular facts from one comment-storage payload.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct CommentStorageSnapshot<'source> {
    text: Option<&'source str>,
    creation_date: Option<DateSnapshot>,
    author: Option<ReferenceSnapshot>,
    storage_uuid: Option<UuidSnapshot>,
}

impl<'source> CommentStorageSnapshot<'source> {
    #[must_use]
    pub const fn text(self) -> Option<&'source str> {
        self.text
    }

    #[must_use]
    pub const fn creation_date(self) -> Option<DateSnapshot> {
        self.creation_date
    }

    #[must_use]
    pub const fn author(self) -> Option<ReferenceSnapshot> {
        self.author
    }

    #[must_use]
    pub const fn storage_uuid(self) -> Option<UuidSnapshot> {
        self.storage_uuid
    }
}

impl fmt::Debug for CommentStorageSnapshot<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("CommentStorageSnapshot")
            .field("text", &self.text)
            .field("creation_date", &self.creation_date)
            .field("author", &self.author)
            .field("storage_uuid", &self.storage_uuid)
            .finish()
    }
}

/// Streaming hook for source-ordered `TSD.CommentStorageArchive.replies`.
///
/// A callback can observe validated records before the enclosing root has
/// completed parity and validation. A later wire, parity, or callback error
/// does not roll back earlier calls; callers should stage side effects until
/// the decode returns `Ok`.
pub trait CommentStorageVisitor {
    fn visit_reply(&mut self, _reply: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl CommentStorageVisitor for () {}

#[cfg(test)]
mod tests;
