//! Bounded, source-preserving ownership for the outer `KN.ThemeArchive`.
//!
//! The `TSS.ThemeArchive` value in field one is deliberately opaque. This
//! module owns the Keynote envelope, projects the selected references and
//! scalars through a hidden Buffa lazy view, and keeps every unselected field
//! as an exact source span. Classic-theme, timing-curve, and
//! motion-background fields are framed but not decoded here.

use std::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod builder;
pub use builder::{ThemeArchiveBuilder, ThemeArchiveEncodeRequirements, ThemeArchiveWrite};

mod rewrite;
pub use rewrite::{
    PreparedThemeArchiveRewrite, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, RewriteReport, prepare_theme_archive_rewrite, rewrite_theme_archive,
    rewrite_theme_archive_with_report,
};
use rewrite::{selected_index, validate_reference_identifier, validate_reference_slice};

mod read;
pub use read::{decode_theme_archive, decode_theme_archive_with_report};

mod wire;
use wire::{
    Budget, append_length_delimited, append_reference_field, append_reference_payload,
    append_varint_field, decode_int32, encoded_field_len, encoded_reference_field_len,
    encoded_reference_payload_len, mark_singular, next_field, next_field_unchecked,
    reference_field_count, reference_field_count_from_payload, reference_snapshot_unchecked,
    require_canonical, require_length_delimited, require_varint, selected_reference_payload,
};

mod plan;
use plan::{
    Replacement, RewritePlan, absent_replacements, measure_rewrite, raw_template_for_desired,
    replacement_for_field,
};

mod limits;
use limits::{
    admit_output, check_limit, checked_add, ensure_input, ensure_requirements, validate_options,
};

const THEME_SUPER_FIELD: u32 = 1;
const THEME_TEMPLATES_FIELD: u32 = 2;
const THEME_UUID_FIELD: u32 = 3;
const THEME_DEFAULT_TEMPLATE_FIELD: u32 = 5;
const THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD: u32 = 6;
const THEME_DEFAULT_TEMPLATE_GUESS_FIELD: u32 = 7;
const THEME_LIVE_VIDEO_FIELD: u32 = 9;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_AUTOMATIC_LIMIT: usize = 512 * 1024 * 1024;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Which finite resource ceiling rejected a source or transaction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DecodeLimit {
    /// Complete input bytes inspected by the transaction.
    InputBytes,
    /// Encoded fields visited by the strict and replay passes.
    Fields,
    /// Aggregate source and projection work charged before execution.
    WorkBytes,
    /// Candidate output bytes.
    OutputBytes,
    /// Logical output allocations.
    Allocations,
    /// Source and candidate bytes retained together.
    RetainedBytes,
    /// Candidate staging bytes.
    ScratchBytes,
    /// Maximum nested protobuf depth.
    Nesting,
    /// Number of repeated template records.
    TemplateReferences,
}

impl fmt::Display for DecodeLimit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        let name = match self {
            Self::InputBytes => "input bytes",
            Self::Fields => "fields",
            Self::WorkBytes => "work bytes",
            Self::OutputBytes => "output bytes",
            Self::Allocations => "allocations",
            Self::RetainedBytes => "retained bytes",
            Self::ScratchBytes => "scratch bytes",
            Self::Nesting => "nesting",
            Self::TemplateReferences => "template references",
        };
        formatter.write_str(name)
    }
}

/// Stable category for a bounded outer-theme failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DecodeErrorKind {
    /// Malformed protobuf framing or a selected-field wire violation.
    InvalidFormat(String),
    /// A finite resource ceiling was exceeded.
    Resource {
        /// Rejected resource category.
        limit: DecodeLimit,
        /// Observed or requested amount.
        observed: usize,
        /// Applied ceiling.
        maximum: usize,
    },
    /// A required selected field was absent.
    MissingRequired(String),
    /// A singular selected field appeared more than once.
    DuplicateSingular(String),
    /// A selected varint, key, or scalar used a non-canonical form.
    NonCanonical(String),
    /// The hidden Buffa projection disagreed with the strict source pass.
    Projection,
    /// A destination buffer could not be reserved.
    Allocation { amount: usize },
}

/// Error returned by a bounded outer-theme operation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

impl DecodeError {
    fn invalid(message: impl Into<String>) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidFormat(message.into()),
        }
    }

    fn resource(limit: DecodeLimit, observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Resource {
                limit,
                observed,
                maximum,
            },
        }
    }

    fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field.into()),
        }
    }

    fn duplicate(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field.into()),
        }
    }

    fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason.into()),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    /// Return the stable failure category.
    #[must_use]
    pub const fn kind(&self) -> &DecodeErrorKind {
        &self.kind
    }

    /// Return the rejected finite resource, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource { limit, .. } => Some(limit),
            _ => None,
        }
    }

    /// Return the requested allocation amount, if reservation failed.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the missing selected field, if any.
    #[must_use]
    pub fn missing_required_field(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field.as_str()),
            _ => None,
        }
    }

    /// Return the duplicate selected field, if any.
    #[must_use]
    pub fn duplicate_singular_field(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field.as_str()),
            _ => None,
        }
    }

    /// Return the selected-field canonicality reason, if any.
    #[must_use]
    pub fn noncanonical_reason(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason.as_str()),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::InvalidFormat(message) => formatter.write_str(message),
            DecodeErrorKind::Resource {
                limit,
                observed,
                maximum,
            } => write!(
                formatter,
                "Keynote theme {limit} limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "Keynote theme required field {field} is absent")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(
                    formatter,
                    "Keynote theme field {field} occurs more than once"
                )
            },
            DecodeErrorKind::NonCanonical(reason) => formatter.write_str(reason),
            DecodeErrorKind::Projection => {
                formatter.write_str("Keynote theme Buffa projection disagreed with strict source")
            },
            DecodeErrorKind::Allocation { amount } => {
                write!(
                    formatter,
                    "Keynote theme allocation of {amount} bytes failed"
                )
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self::invalid(format!("Buffa Keynote theme projection: {error}"))
    }
}

/// Finite limits for one theme source or rewrite transaction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
    max_template_references: usize,
}

impl DecodeOptions {
    /// Build an explicit finite policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_output_bytes: max_message_bytes,
            max_allocations: 1,
            max_retained_bytes: max_message_bytes,
            max_scratch_bytes: max_message_bytes,
            max_template_references: max_fields,
        }
    }

    /// Build a meaningful finite profile from a known source width.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(8).clamp(1, MAX_AUTOMATIC_LIMIT),
            bytes.saturating_mul(32).clamp(1, MAX_AUTOMATIC_LIMIT),
            MAX_RECURSION_LIMIT,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).clamp(1, MAX_AUTOMATIC_LIMIT))
        .with_max_retained_bytes(bytes.saturating_mul(4).clamp(1, MAX_AUTOMATIC_LIMIT))
        .with_max_scratch_bytes(bytes.saturating_mul(2).clamp(1, MAX_AUTOMATIC_LIMIT))
        .with_max_template_references(bytes.saturating_mul(2).clamp(1, MAX_AUTOMATIC_LIMIT))
    }

    /// Replace the input-byte ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(self, maximum: usize) -> Self {
        self.with_max_message_bytes(maximum)
    }

    /// Replace the input-byte ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Replace the encoded-field ceiling.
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

    /// Replace the candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the logical output-allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace the source-plus-candidate retained-byte ceiling.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace the candidate scratch-byte ceiling.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Replace the repeated template-reference ceiling.
    #[must_use]
    pub const fn with_max_template_references(mut self, maximum: usize) -> Self {
        self.max_template_references = maximum;
        self
    }

    /// Replace the protobuf nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }

    fn internal_for(source_len: usize) -> Self {
        Self::new(
            source_len.max(1),
            MAX_AUTOMATIC_LIMIT,
            MAX_AUTOMATIC_LIMIT,
            MAX_RECURSION_LIMIT,
        )
        .with_max_output_bytes(MAX_AUTOMATIC_LIMIT)
        .with_max_retained_bytes(MAX_AUTOMATIC_LIMIT)
        .with_max_scratch_bytes(MAX_AUTOMATIC_LIMIT)
        .with_max_template_references(MAX_AUTOMATIC_LIMIT)
    }
}

impl Default for DecodeOptions {
    fn default() -> Self {
        Self::new(
            64 * 1024 * 1024,
            1_000_000,
            256 * 1024 * 1024,
            MAX_RECURSION_LIMIT,
        )
        .with_max_output_bytes(128 * 1024 * 1024)
        .with_max_retained_bytes(192 * 1024 * 1024)
        .with_max_scratch_bytes(128 * 1024 * 1024)
        .with_max_template_references(1_000_000)
    }
}

/// Exact charged consumption of a successful borrowed decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    template_references: usize,
}

impl DecodeReport {
    /// Input bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Alias for input bytes.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
    }

    /// Strict and replay field visits charged before execution.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate source and projection work charged before execution.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested depth observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations performed by the borrowed decode.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Scratch bytes allocated by the borrowed decode.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Number of template records validated.
    #[must_use]
    pub const fn template_references(self) -> usize {
        self.template_references
    }
}

/// One selected TSP reference projected from the Keynote envelope.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeReferenceSnapshot {
    /// Required native object identifier.
    pub identifier: u64,
    /// Optional deprecated type marker.
    pub deprecated_type: Option<i32>,
    /// Optional deprecated external marker.
    pub deprecated_is_external: Option<bool>,
}

impl ThemeReferenceSnapshot {
    /// Construct a reference containing only its required identifier.
    #[must_use]
    pub const fn new(identifier: u64) -> Self {
        Self {
            identifier,
            deprecated_type: None,
            deprecated_is_external: None,
        }
    }

    /// Encode this reference as canonical nested protobuf bytes.
    ///
    /// # Errors
    ///
    /// A typed invalid-source [`DecodeError`] when the identifier is zero (no
    /// panicking twin).
    pub fn encode(self) -> Result<Vec<u8>, DecodeError> {
        if self.identifier == 0 {
            return Err(DecodeError::invalid(
                "TSP.Reference.identifier must be non-zero",
            ));
        }
        let mut output = Vec::new();
        append_reference_payload(&mut output, self);
        Ok(output)
    }
}

/// Borrowed, source-preserving view of one complete outer theme archive.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeArchiveSnapshot<'source> {
    source: &'source [u8],
    super_bytes: &'source [u8],
    uuid: Option<&'source str>,
    template_references: usize,
    default_template_slide_node: Option<ThemeReferenceSnapshot>,
    default_template_slide_node_reference: Option<ThemeReferenceSnapshot>,
    default_template_slide_node_is_our_best_guess: Option<bool>,
    live_video_source_collection: Option<ThemeReferenceSnapshot>,
}

impl<'source> ThemeArchiveSnapshot<'source> {
    /// Return the complete source bytes.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Return the opaque TSS theme payload from field one.
    #[must_use]
    pub const fn super_bytes(self) -> &'source [u8] {
        self.super_bytes
    }

    /// Return the optional UUID.
    #[must_use]
    pub const fn uuid(self) -> Option<&'source str> {
        self.uuid
    }

    /// Return template references in native source order.
    #[must_use]
    pub const fn templates(self) -> ThemeReferenceFields<'source> {
        ThemeReferenceFields {
            source: self.source,
            cursor: 0,
            remaining: self.template_references,
        }
    }

    /// Return the number of template records.
    #[must_use]
    pub const fn template_count(self) -> usize {
        self.template_references
    }

    /// Return the optional default slide-node reference.
    #[must_use]
    pub const fn default_template_slide_node(self) -> Option<ThemeReferenceSnapshot> {
        self.default_template_slide_node
    }

    /// Return the optional default slide-node reference object.
    #[must_use]
    pub const fn default_template_slide_node_reference(self) -> Option<ThemeReferenceSnapshot> {
        self.default_template_slide_node_reference
    }

    /// Return the optional default-reference heuristic flag.
    #[must_use]
    pub const fn default_template_slide_node_is_our_best_guess(self) -> Option<bool> {
        self.default_template_slide_node_is_our_best_guess
    }

    /// Return the optional live-video source collection reference.
    #[must_use]
    pub const fn live_video_source_collection(self) -> Option<ThemeReferenceSnapshot> {
        self.live_video_source_collection
    }
}

/// Bounded source iterator for field-two template references.
#[derive(Debug, Clone, Copy)]
pub struct ThemeReferenceFields<'source> {
    source: &'source [u8],
    cursor: usize,
    remaining: usize,
}

impl Iterator for ThemeReferenceFields<'_> {
    type Item = ThemeReferenceSnapshot;

    fn next(&mut self) -> Option<Self::Item> {
        while self.remaining != 0 {
            let field = next_field_unchecked(self.source, &mut self.cursor)?;
            if field.number != THEME_TEMPLATES_FIELD {
                continue;
            }
            let payload = field.payload?;
            let reference = reference_snapshot_unchecked(payload)?;
            self.remaining -= 1;
            return Some(reference);
        }
        None
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Patch<T> {
    Preserve,
    Clear,
    Replace(T),
}

#[derive(Debug, Clone, Copy)]
struct Preflight<'source> {
    super_bytes: &'source [u8],
    uuid: Option<&'source str>,
    template_references: usize,
    template_payload_bytes: usize,
    selected_nested_bytes: usize,
    default_template_slide_node: Option<ThemeReferenceSnapshot>,
    default_template_slide_node_reference: Option<ThemeReferenceSnapshot>,
    default_template_slide_node_is_our_best_guess: Option<bool>,
    live_video_source_collection: Option<ThemeReferenceSnapshot>,
}

#[cfg(test)]
mod tests;
