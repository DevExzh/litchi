//! Bounded, source-preserving ownership for the shared iWork theme archive.
//!
//! TSS.ThemeArchive uses proto2 extension numbers for five application preset
//! families. A generated base message cannot be used as a round-trip owner:
//! it would either discard extension bytes or require an input-width generated
//! repeated graph. This module keeps the complete wrapper and base source
//! bytes authoritative, validates the native wire shape with finite limits,
//! and uses a private lazy Buffa view as an independent check for the
//! singular envelope and identifier fields. Format-focused builders may
//! provide complete encoded preset records for a new package; live catalog
//! edits use the bounded typed reference-list rewrite below, so the host does
//! not need to own a generated `IWorkThemeArchive` graph.

use std::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod builder;
pub use builder::{ThemeArchiveBuilder, ThemeArchiveWrite};

mod rewrite;
pub use rewrite::{
    PreparedThemeArchiveRewrite, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, RewriteReport, prepare_theme_archive_rewrite,
    prepare_theme_archive_rewrite_with_prior_report, rewrite_theme_archive,
    rewrite_theme_archive_with_prior_report, rewrite_theme_archive_with_report,
};

mod read;
use read::{
    BaseSpans, FieldPatch, Preflight, RawFieldScope, Span, WireField, decode_theme_archive_internal,
};
pub use read::{
    LengthDelimitedFields, RawFields, ReferenceFields, admit_theme_archive_copy,
    decode_theme_archive, decode_theme_archive_with_report, first_theme_reference,
    project_theme_references, theme_reference_list_matches_with_report,
};

mod references;
pub use references::rewrite_theme_extension_reference_list;
use references::{emit_reference_list_payload, measure_reference_list_payload};

mod measure;
use measure::{
    account_candidate_matches_write, account_candidate_readback, account_emission,
    account_matches_write, account_reference_fields_match, account_reference_projection,
    all_patches, ensure_requirements, measure_rewrite, patch_field, patch_for,
    snapshot_extension_payload,
};

mod emit;
use emit::{
    append_raw_field, append_reference_field, append_varint_field, emit_wrapper, encoded_field_len,
    encoded_reference_field_len, encoded_varint_field_len, push_varint,
};

mod wire;
use wire::{
    Budget, extension_field, extension_from_field, extension_index, extension_patch_index,
    extension_reference_field, field_overflow, is_known_base_or_extension, next_field,
    output_overflow, payload, read_varint, reference_snapshot, require_wire, retained_overflow,
    scan_fields, validate_color, validate_options, validate_reference, validate_theme_extension,
    validate_uuid, work_overflow,
};

const THEME_SUPER_FIELD: u32 = 1;
const LEGACY_STYLESHEET_FIELD: u32 = 1;
const THEME_IDENTIFIER_FIELD: u32 = 3;
const DOCUMENT_STYLESHEET_FIELD: u32 = 4;
const OLD_PRESET_UUIDS_FIELD: u32 = 5;
const NEW_PRESET_UUIDS_FIELD: u32 = 6;
const COLOR_PRESETS_FIELD: u32 = 10;
const DRAWING_PRESETS_FIELD: u32 = 100;
const TEXT_PRESETS_FIELD: u32 = 110;
const CHART_PRESETS_FIELD: u32 = 120;
const TABLE_PRESETS_FIELD: u32 = 200;
const APPLICATION_PRESETS_FIELD: u32 = 210;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;
const MAX_RECURSION_LIMIT: u32 = 64;

const EXTENSION_FIELDS: [u32; 5] = [
    DRAWING_PRESETS_FIELD,
    TEXT_PRESETS_FIELD,
    CHART_PRESETS_FIELD,
    TABLE_PRESETS_FIELD,
    APPLICATION_PRESETS_FIELD,
];

/// Which finite resource ceiling rejected an input or rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DecodeLimit {
    /// Source bytes inspected by the transaction.
    InputBytes,
    /// Number of encoded fields visited.
    Fields,
    /// Aggregate strict-scan and Buffa work bytes.
    WorkBytes,
    /// Candidate output bytes.
    OutputBytes,
    /// Logical output allocation events.
    Allocations,
    /// Source and candidate bytes retained together.
    RetainedBytes,
    /// Candidate staging bytes.
    ScratchBytes,
    /// Maximum nested protobuf depth.
    Nesting,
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
        };
        formatter.write_str(name)
    }
}

/// Stable category for a theme decode or rewrite failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DecodeErrorKind {
    /// Malformed protobuf framing or a schema-directed field violation.
    InvalidFormat(String),
    /// A required schema field was absent.
    MissingRequired(String),
    /// A selected scalar or wire representation was not canonical.
    NonCanonical(String),
    /// A finite input, output, or aggregate budget was exceeded.
    Resource {
        /// The rejected resource category.
        limit: DecodeLimit,
        /// Amount requested or observed.
        observed: usize,
        /// Configured ceiling.
        maximum: usize,
    },
    /// A singular native field appeared more than once where the owner needs
    /// one unambiguous extension or wrapper edge.
    DuplicateSingular(String),
    /// The generated lazy projection disagreed with the strict source pass.
    Projection,
    /// The requested candidate capacity could not be reserved.
    Allocation { amount: usize },
}

/// Error returned by the bounded theme owner.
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

    fn missing(field: impl Into<String>) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field.into()),
        }
    }

    fn noncanonical(reason: impl Into<String>) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason.into()),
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

    fn duplicate(field: impl Into<String>) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field.into()),
        }
    }

    fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    /// Return the stable error category.
    #[must_use]
    pub const fn kind(&self) -> &DecodeErrorKind {
        &self.kind
    }

    /// Return the rejected resource category, if this was a finite-limit
    /// failure.
    #[must_use]
    pub fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource { limit, .. } => Some(limit),
            _ => None,
        }
    }

    /// Return the duplicate singular field name, if present.
    #[must_use]
    pub fn duplicate_singular_field(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field.as_str()),
            _ => None,
        }
    }

    /// Return the missing required field, if present.
    #[must_use]
    pub fn missing_required_field(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field.as_str()),
            _ => None,
        }
    }

    /// Return the canonicality failure reason, if present.
    #[must_use]
    pub fn noncanonical_reason(&self) -> Option<&str> {
        match &self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason.as_str()),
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
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::InvalidFormat(message) => formatter.write_str(message),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "theme required field {field} is absent")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "theme non-canonical representation: {reason}")
            },
            DecodeErrorKind::Resource {
                limit,
                observed,
                maximum,
            } => write!(
                formatter,
                "theme {limit} limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "theme field {field} occurs more than once")
            },
            DecodeErrorKind::Projection => {
                formatter.write_str("theme Buffa projection disagreed with strict wire pass")
            },
            DecodeErrorKind::Allocation { amount } => {
                write!(formatter, "theme allocation of {amount} bytes failed")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self::invalid(format!("Buffa theme projection: {error}"))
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
}

impl DecodeOptions {
    /// Build an explicit finite input, field, work, and nesting policy.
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
        }
    }

    /// Construct a finite profile derived from one known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(8).clamp(1, MAX_AUTOMATIC_LIMIT),
            bytes.saturating_mul(32).clamp(1, MAX_AUTOMATIC_LIMIT),
            8,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).clamp(1, MAX_AUTOMATIC_LIMIT))
        .with_max_retained_bytes(bytes.saturating_mul(4).clamp(1, MAX_AUTOMATIC_LIMIT))
        .with_max_scratch_bytes(bytes.saturating_mul(2).clamp(1, MAX_AUTOMATIC_LIMIT))
    }

    /// Replace the source-byte ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Compatibility spelling for callers using input terminology.
    #[must_use]
    pub const fn with_max_input_bytes(self, maximum: usize) -> Self {
        self.with_max_message_bytes(maximum)
    }

    /// Replace the field-visit ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace the aggregate work-byte ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace the candidate output-byte ceiling.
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

    /// Replace the maximum protobuf nesting depth.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    /// Extend the aggregate field and work ceilings with a report that has
    /// already been charged by the same caller transaction.
    ///
    /// Source, output, retained, and scratch ceilings remain unchanged: the
    /// prior decode owns no candidate buffer. Callers must only pass a report
    /// produced for the same source and operation ledger.
    #[must_use]
    pub const fn with_additional_report(mut self, report: DecodeReport) -> Self {
        self.max_fields = self.max_fields.saturating_add(report.fields);
        self.max_work_bytes = self.max_work_bytes.saturating_add(report.work_bytes);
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
}

/// Identity of the borrowed source region whose accounting was charged.
///
/// The pointer is safe to compare while a borrowed snapshot is alive: two
/// distinct live source regions cannot occupy the same address and length.
/// Keeping this token private prevents callers from manufacturing a report
/// for an unrelated source while preserving the report's `Copy` API.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct SourceToken {
    address: usize,
    length: usize,
}

impl SourceToken {
    fn for_source(source: &[u8]) -> Self {
        Self {
            address: source.as_ptr() as usize,
            length: source.len(),
        }
    }

    fn matches(self, source: &[u8]) -> bool {
        self == Self::for_source(source)
    }
}

/// Exact consumption of one successful theme decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    source_token: SourceToken,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    /// Source bytes inspected.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    /// Alias for source_bytes.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.source_bytes
    }

    /// Strict field visits, including unknown fields and group delimiters.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-plus-Buffa work charged by the decode.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested protobuf depth observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations performed by the borrowed decode.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the borrowed snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Scratch bytes allocated by the borrowed decode.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Borrowed semantic and source-preserving view of one complete theme.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeArchiveSnapshot<'source> {
    source: &'source [u8],
    theme: &'source [u8],
    base: BaseSpans,
    identifier: Option<&'source str>,
}

/// One borrowed TSP reference selected from a theme base or preset family.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeReferenceSnapshot {
    /// Native object identifier.
    pub identifier: u64,
    /// Optional deprecated type marker.
    pub deprecated_type: Option<i32>,
    /// Optional external-reference marker.
    pub deprecated_is_external: Option<bool>,
}

impl ThemeReferenceSnapshot {
    /// Construct a canonical reference with only its required identifier.
    #[must_use]
    pub const fn new(identifier: u64) -> Self {
        Self {
            identifier,
            deprecated_type: None,
            deprecated_is_external: None,
        }
    }

    /// Encode this reference as a bounded TSP.Reference payload.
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
        append_varint_field(&mut output, 1, self.identifier);
        if let Some(value) = self.deprecated_type {
            append_varint_field(&mut output, 2, value as i64 as u64);
        }
        if let Some(value) = self.deprecated_is_external {
            append_varint_field(&mut output, 3, u64::from(value));
        }
        Ok(output)
    }
}

/// Extension family whose repeated reference fields can be projected.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ThemeExtension {
    /// TSD drawing presets (field 100).
    Drawing,
    /// TSWP text presets (field 110).
    Text,
    /// TSCH chart presets (field 120).
    Chart,
    /// TST table presets (field 200).
    Table,
    /// TSA application presets (field 210).
    Application,
}

impl<'source> ThemeArchiveSnapshot<'source> {
    /// Return the complete wrapper bytes.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Return the complete inner TSS.ThemeArchive bytes.
    #[must_use]
    pub const fn theme_raw(self) -> &'source [u8] {
        self.theme
    }

    /// Return the optional legacy stylesheet reference payload.
    #[must_use]
    pub fn legacy_stylesheet(self) -> Option<&'source [u8]> {
        self.base.legacy.map(|span| span.payload(self.theme))
    }

    /// Return the typed legacy stylesheet reference when present.
    #[must_use]
    pub fn legacy_stylesheet_reference(self) -> Option<ThemeReferenceSnapshot> {
        self.legacy_stylesheet().map(reference_snapshot)
    }

    /// Return the optional theme identifier.
    #[must_use]
    pub fn theme_identifier(self) -> Option<&'source str> {
        self.identifier
    }

    /// Return the optional document stylesheet reference payload.
    #[must_use]
    pub fn document_stylesheet(self) -> Option<&'source [u8]> {
        self.base.document.map(|span| span.payload(self.theme))
    }

    /// Return the typed document stylesheet reference when present.
    #[must_use]
    pub fn document_stylesheet_reference(self) -> Option<ThemeReferenceSnapshot> {
        self.document_stylesheet().map(reference_snapshot)
    }

    /// Return repeated old preset-replacement UUID payloads in source order.
    ///
    /// The bounded owner validates each payload as a complete TSP.UUID and
    /// preserves it exactly. New-package construction remains with the
    /// focused format builder that supplies these records.
    #[must_use]
    pub fn old_uuid_payloads(self) -> LengthDelimitedFields<'source> {
        LengthDelimitedFields::new(self.theme, OLD_PRESET_UUIDS_FIELD)
    }

    /// Return repeated new preset-replacement UUID payloads in source order.
    #[must_use]
    pub fn new_uuid_payloads(self) -> LengthDelimitedFields<'source> {
        LengthDelimitedFields::new(self.theme, NEW_PRESET_UUIDS_FIELD)
    }

    /// Return repeated color preset payloads in source order. Each payload is
    /// validated as a TSP.Color and remains source-owned for exact roundtrip.
    #[must_use]
    pub fn color_preset_payloads(self) -> LengthDelimitedFields<'source> {
        LengthDelimitedFields::new(self.theme, COLOR_PRESETS_FIELD)
    }

    /// Return the raw drawing preset extension payload.
    #[must_use]
    pub fn drawing_presets(self) -> Option<&'source [u8]> {
        self.extension(DRAWING_PRESETS_FIELD)
    }

    /// Return the raw text preset extension payload.
    #[must_use]
    pub fn text_presets(self) -> Option<&'source [u8]> {
        self.extension(TEXT_PRESETS_FIELD)
    }

    /// Return the raw chart preset extension payload.
    #[must_use]
    pub fn chart_presets(self) -> Option<&'source [u8]> {
        self.extension(CHART_PRESETS_FIELD)
    }

    /// Return the raw table preset extension payload.
    #[must_use]
    pub fn table_presets(self) -> Option<&'source [u8]> {
        self.extension(TABLE_PRESETS_FIELD)
    }

    /// Return the raw application preset extension payload.
    #[must_use]
    pub fn application_presets(self) -> Option<&'source [u8]> {
        self.extension(APPLICATION_PRESETS_FIELD)
    }

    /// Iterate one extension family's repeated TSP reference field.
    ///
    /// The selected field numbers are the native preset-list fields: drawing
    /// 4 through 9, text 1 through 8, chart 1, table 1 or 2, and application
    /// 1 or 2. Non-reference fields yield an empty iterator.
    #[must_use]
    pub fn extension_references(
        self,
        extension: ThemeExtension,
        field_number: u32,
    ) -> ReferenceFields<'source> {
        let payload = match extension {
            ThemeExtension::Drawing => self.drawing_presets(),
            ThemeExtension::Text => self.text_presets(),
            ThemeExtension::Chart => self.chart_presets(),
            ThemeExtension::Table => self.table_presets(),
            ThemeExtension::Application => self.application_presets(),
        };
        ReferenceFields::new(payload.unwrap_or_default(), field_number)
    }

    /// Iterate exact encoded wrapper fields that are not the required theme
    /// envelope.
    #[must_use]
    pub fn unknown_wrapper_fields(self) -> RawFields<'source> {
        RawFields::new(self.source, RawFieldScope::Wrapper)
    }

    /// Iterate exact encoded inner fields that are not an owned base field or
    /// one of the five known extension families.
    #[must_use]
    pub fn unknown_base_fields(self) -> RawFields<'source> {
        RawFields::new(self.theme, RawFieldScope::Base)
    }

    fn extension(self, field_number: u32) -> Option<&'source [u8]> {
        let index = EXTENSION_FIELDS
            .iter()
            .position(|number| *number == field_number)
            .expect("theme extension field");
        self.base.extensions[index].map(|span| span.payload(self.theme))
    }
}

#[cfg(test)]
mod tests;
