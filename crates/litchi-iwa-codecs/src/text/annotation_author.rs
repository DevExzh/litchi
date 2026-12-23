//! Strict, source-preserving Buffa views for iWork annotation authors.
//!
//! The package owner supplies all author policy (including generated names,
//! public identifiers, and archive object identities).  This module owns only
//! the wire schema, finite resource accounting, and the small borrowed
//! author/storage values needed by the three format adapters.  The original
//! payload remains the preservation representation; storage rewrites copy it
//! and alter only one selected repeated reference field.

use core::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
use read::{Budget, decode_storage_strict, parity_storage, reserve_push};
pub use read::{
    decode_annotation_author, decode_annotation_author_archive, decode_annotation_author_storage,
    decode_annotation_author_storage_archive, decode_annotation_author_storage_with_report,
    decode_annotation_author_with_report, decode_author, decode_author_storage,
};

mod encode;
#[cfg(test)]
use encode::EncodeErrorKind;
pub use encode::{
    AnnotationAuthorStorageWrite, AnnotationAuthorWrite, AuthorColorWrite, AuthorStorageWrite,
    AuthorWrite, ColorWrite, EncodeError, EncodeLimit, EncodeOptions, EncodeReport,
    canonical_annotation_author, canonical_annotation_author_storage, canonical_author,
    canonical_author_storage, encode_annotation_author, encode_annotation_author_storage,
    encode_annotation_author_storage_with_report, encode_annotation_author_with_report,
};
use encode::{length_field_len, varint_field_len};

mod rewrite;
pub use rewrite::{
    AnnotationAuthorStorageRewrite, AuthorStorageRewrite, PreparedAnnotationAuthorStorageRewrite,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteReport,
    prepare_annotation_author_storage_rewrite, prepare_author_storage_rewrite,
    rewrite_annotation_author_storage, rewrite_author_storage,
};

const AUTHOR_NAME_FIELD: u32 = 1;
const AUTHOR_COLOR_FIELD: u32 = 2;
const AUTHOR_PUBLIC_ID_FIELD: u32 = 3;
const AUTHOR_IS_PUBLIC_FIELD: u32 = 4;
const AUTHOR_PUBLIC_IDS_FIELD: u32 = 5;
const COLOR_MODEL_FIELD: u32 = 1;
const COLOR_RED_FIELD: u32 = 3;
const COLOR_GREEN_FIELD: u32 = 4;
const COLOR_BLUE_FIELD: u32 = 5;
const COLOR_ALPHA_FIELD: u32 = 6;
const COLOR_CYAN_FIELD: u32 = 7;
const COLOR_MAGENTA_FIELD: u32 = 8;
const COLOR_YELLOW_FIELD: u32 = 9;
const COLOR_BLACK_FIELD: u32 = 10;
const COLOR_WHITE_FIELD: u32 = 11;
const COLOR_RGBSPACE_FIELD: u32 = 12;
const STORAGE_AUTHOR_FIELD: u32 = 1;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;
const MAX_RECURSION_LIMIT: u32 = 64;
const DEFAULT_RECURSION_LIMIT: u32 = 16;
const MAX_DEFAULT_FIELDS: usize = 4096;
const MAX_DEFAULT_REFERENCES: usize = 1024;
const MAX_DEFAULT_TEXT_BYTES: usize = 256 * 1024;
const MAX_DEFAULT_WORK_BYTES: usize = 4 * 1024 * 1024;
const MAX_DEFAULT_OUTPUT_BYTES: usize = 512 * 1024;
const MAX_DEFAULT_ALLOCATIONS: usize = 4096;

/// Finite limits for one author or author-storage payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_references: usize,
    max_text_bytes: usize,
    max_allocations: usize,
}

impl DecodeOptions {
    /// Construct an explicit finite wire and allocation policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
        max_text_bytes: usize,
        max_allocations: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
            max_text_bytes,
            max_allocations,
        }
    }

    /// Build a bounded profile from a known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes.saturating_add(64),
            bytes.saturating_mul(8).max(16),
            bytes.saturating_mul(64).max(128),
            DEFAULT_RECURSION_LIMIT,
            MAX_DEFAULT_REFERENCES,
            bytes.saturating_mul(8).max(64),
            MAX_DEFAULT_ALLOCATIONS,
        )
    }

    /// Return a conservative profile for an empty canonical payload.
    #[must_use]
    pub const fn default_profile() -> Self {
        Self::new(
            MAX_DEFAULT_OUTPUT_BYTES,
            MAX_DEFAULT_FIELDS,
            MAX_DEFAULT_WORK_BYTES,
            DEFAULT_RECURSION_LIMIT,
            MAX_DEFAULT_REFERENCES,
            MAX_DEFAULT_TEXT_BYTES,
            MAX_DEFAULT_ALLOCATIONS,
        )
    }

    /// Replace the source/output message-byte ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Replace the aggregate field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace the aggregate work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace the reference-count ceiling.
    #[must_use]
    pub const fn with_max_references(mut self, maximum: usize) -> Self {
        self.max_references = maximum;
        self
    }

    /// Replace the text-byte ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }

    /// Replace the logical allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            // Buffa accounts repeated borrowed strings and deferred message
            // fragments through this shared budget. Zero would reject every
            // valid repeated author ID/reference before the handwritten
            // preflight gets a chance to account the same work.
            .with_element_memory_limit(self.max_work_bytes)
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Exact strict consumption of one author/storage decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    text_bytes: usize,
    allocations: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    #[must_use]
    pub const fn input_bytes(self) -> usize {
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

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

/// Typed bounded decode failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(DecodeLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    InvalidUtf8(&'static str),
    NonFiniteColor(&'static str),
    Invalid,
}

/// Finite resource category exceeded by strict decoding.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    Bytes { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    References { observed: usize, maximum: usize },
    Text { observed: usize, maximum: usize },
    Allocations { observed: usize, maximum: usize },
    Scratch { observed: usize, maximum: usize },
    Retained { observed: usize, maximum: usize },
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

    const fn nonfinite_color(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonFiniteColor(field),
        }
    }

    /// Return the finite resource failure, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the missing required field, if any.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Return the duplicated singular field, if any.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the canonical-wire reason, if any.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return the invalid UTF-8 field, if any.
    #[must_use]
    pub const fn invalid_utf8_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::InvalidUtf8(field) => Some(field),
            _ => None,
        }
    }

    /// Return the non-finite color field, if any.
    #[must_use]
    pub const fn nonfinite_color_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonFiniteColor(field) => Some(field),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author output-byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author field limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author work limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author nesting limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::References { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author reference limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author text limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author allocation limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author scratch limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author retained-byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "{field} is invalid UTF-8"),
            DecodeErrorKind::NonFiniteColor(field) => write!(formatter, "{field} is non-finite"),
            DecodeErrorKind::Invalid => {
                formatter.write_str("invalid iWork annotation-author payload")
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
                maximum: MAX_RECURSION_LIMIT,
            }),
            other => Self {
                kind: DecodeErrorKind::Wire(other),
            },
        }
    }
}

/// Lossless scalar color facts from an annotation author.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColorSnapshot {
    model: i32,
    red: Option<f32>,
    green: Option<f32>,
    blue: Option<f32>,
    alpha: Option<f32>,
    cyan: Option<f32>,
    magenta: Option<f32>,
    yellow: Option<f32>,
    black: Option<f32>,
    white: Option<f32>,
    rgbspace: Option<i32>,
}

impl ColorSnapshot {
    #[must_use]
    pub const fn model(self) -> i32 {
        self.model
    }
    #[must_use]
    pub const fn red(self) -> Option<f32> {
        self.red
    }
    #[must_use]
    pub const fn green(self) -> Option<f32> {
        self.green
    }
    #[must_use]
    pub const fn blue(self) -> Option<f32> {
        self.blue
    }
    #[must_use]
    pub const fn alpha(self) -> Option<f32> {
        self.alpha
    }
    #[must_use]
    pub const fn cyan(self) -> Option<f32> {
        self.cyan
    }
    #[must_use]
    pub const fn magenta(self) -> Option<f32> {
        self.magenta
    }
    #[must_use]
    pub const fn yellow(self) -> Option<f32> {
        self.yellow
    }
    #[must_use]
    pub const fn black(self) -> Option<f32> {
        self.black
    }
    #[must_use]
    pub const fn white(self) -> Option<f32> {
        self.white
    }
    #[must_use]
    pub const fn rgbspace(self) -> Option<i32> {
        self.rgbspace
    }
}

/// Borrowed scalar facts from one `TSP.Reference`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AuthorReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl AuthorReferenceSnapshot {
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

/// Concise neutral spelling for one author-storage reference.
pub type AuthorReference = AuthorReferenceSnapshot;

/// Borrowed annotation-author facts. Strings point into the caller payload;
/// repeated public IDs are retained as borrowed references only.
#[derive(Debug, Clone, PartialEq)]
pub struct AnnotationAuthorSnapshot<'source> {
    name: Option<&'source str>,
    color: Option<ColorSnapshot>,
    public_id: Option<&'source str>,
    is_public_author: Option<bool>,
    public_ids: Vec<&'source str>,
}

impl<'source> AnnotationAuthorSnapshot<'source> {
    #[must_use]
    pub const fn name(&self) -> Option<&'source str> {
        self.name
    }

    #[must_use]
    pub const fn color(&self) -> Option<ColorSnapshot> {
        self.color
    }

    #[must_use]
    pub const fn public_id(&self) -> Option<&'source str> {
        self.public_id
    }

    #[must_use]
    pub const fn is_public_author(&self) -> Option<bool> {
        self.is_public_author
    }

    /// Iterate source-ordered repeated `public_ids` without cloning strings.
    pub fn public_ids(&self) -> impl Iterator<Item = &'source str> + '_ {
        self.public_ids.iter().copied()
    }

    #[must_use]
    pub const fn public_id_count(&self) -> usize {
        self.public_ids.len()
    }
}

/// Concise neutral spelling for an annotation-author snapshot.
pub type AuthorSnapshot<'source> = AnnotationAuthorSnapshot<'source>;

/// Borrowed author-storage facts in source order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AnnotationAuthorStorageSnapshot {
    author_refs: Vec<AuthorReferenceSnapshot>,
}

impl AnnotationAuthorStorageSnapshot {
    /// Iterate source-ordered `annotation_author` references.
    pub fn author_refs(&self) -> impl Iterator<Item = AuthorReferenceSnapshot> + '_ {
        self.author_refs.iter().copied()
    }

    /// Compatibility alias for callers that call the field `references`.
    pub fn references(&self) -> impl Iterator<Item = AuthorReferenceSnapshot> + '_ {
        self.author_refs()
    }

    /// Alias emphasizing the native field name.
    pub fn author_references(&self) -> impl Iterator<Item = AuthorReferenceSnapshot> + '_ {
        self.author_refs()
    }

    #[must_use]
    pub const fn author_ref_count(&self) -> usize {
        self.author_refs.len()
    }
}

/// Concise neutral spelling for author storage.
pub type AuthorStorageSnapshot = AnnotationAuthorStorageSnapshot;

#[cfg(test)]
mod tests;
