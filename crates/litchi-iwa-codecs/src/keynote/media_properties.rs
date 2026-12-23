//! Strict, borrowed, source-preserving access to Keynote movie drawable
//! properties.
//!
//! The owned semantic edge is deliberately small:
//! `TSD.MovieArchive.super` -> `TSD.DrawableArchive.{hyperlink,locked,
//! aspect_ratio_locked,accessibility_description}`. The surrounding movie
//! graph, geometry, references, and every unknown field remain caller-owned
//! bytes. A hidden Buffa lazy view cross-checks the selected fields after the
//! strict scanner has established canonical wire and resource limits.

use std::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "media_varint.rs"]
mod media_varint;
use media_varint::{read_varint, varint_len};

mod rewrite;
use rewrite::NormalizedWrite;
pub use rewrite::{
    PreparedMoviePropertiesRewrite, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, RewriteReport, prepare_movie_properties_rewrite, rewrite_movie_properties,
    rewrite_movie_properties_with_report,
};

mod read;
use read::{Accounting, Budget, ParsedField, require_known_framing, scan_source, unique_known};
pub use read::{decode_movie_properties, decode_movie_properties_with_report};

mod limits;
use limits::{
    check_combined_requirements, check_execution_limits, check_report_limits, check_requirements,
    combine_prepare_report, finish_report, residual_options, validate_candidate_output_size,
    validate_input,
};

mod wire;
use wire::parse_message;

mod emit;
use emit::{RewriteMeasure, emit_rewrite, measure_rewrite};
#[cfg(test)]
use emit::{append_bool, append_varint, length_field_len};

const MOVIE_SUPER_FIELD: u32 = 1;
const DRAWABLE_HYPERLINK_FIELD: u32 = 4;
const DRAWABLE_LOCKED_FIELD: u32 = 5;
const DRAWABLE_ASPECT_RATIO_LOCKED_FIELD: u32 = 7;
const DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD: u32 = 8;
const MAX_RECURSION: u32 = 64;
const BUFFA_LOGICAL_ALLOCATIONS: usize = 2;
const EXECUTE_ALLOCATIONS: usize = 4;

/// A finite policy for one MovieArchive properties payload.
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
    /// Construct an explicit finite source/field/work/nesting policy.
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
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Construct a bounded convenience profile for one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(32).max(1),
            16,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).max(1))
        .with_max_allocations(bytes.saturating_mul(8).max(8))
        .with_max_retained_bytes(bytes.saturating_mul(16).max(1))
        .with_max_scratch_bytes(
            bytes
                .saturating_mul(size_of::<ParsedField>())
                .saturating_mul(16)
                .max(1),
        )
    }

    /// Replace the source/input ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Replace the candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace field/work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, fields: usize, work_bytes: usize) -> Self {
        self.max_fields = fields;
        self.max_work_bytes = work_bytes;
        self
    }

    /// Replace nesting ceiling.
    #[must_use]
    pub const fn with_recursion_limit(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    /// Replace the logical allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace retained-byte ceiling.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace scratch-byte ceiling.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Return the source/input ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_message_bytes
    }

    /// Return the candidate-output ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            // The handwritten scanner owns preservation of unknown fields;
            // Buffa must not materialize any of them.
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Resource axis rejected by strict decoding or prepared execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Input source bytes.
    Bytes { observed: usize, maximum: usize },
    /// Strict wire-field visits.
    Fields { observed: usize, maximum: usize },
    /// Strict and projection work bytes.
    Work { observed: usize, maximum: usize },
    /// Protobuf nesting depth.
    Nesting { observed: u32, maximum: u32 },
    /// Logical staging allocations.
    Allocations { observed: usize, maximum: usize },
    /// Source and candidate bytes retained together.
    Retained { observed: usize, maximum: usize },
    /// Reserved parser/output scratch bytes.
    Scratch { observed: usize, maximum: usize },
    /// Candidate output bytes.
    Output { observed: usize, maximum: usize },
}

/// Strict properties codec failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Plain(&'static str),
    Wire(buffa::DecodeError),
    Limit(DecodeLimit),
    Duplicate(&'static str),
    WrongWire(&'static str),
    NonCanonical(&'static str),
    InvalidUtf8(&'static str),
    Projection,
    Allocation(usize),
}

impl DecodeError {
    const fn plain(message: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Plain(message),
        }
    }

    const fn limit(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
        }
    }

    const fn duplicate(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Duplicate(field),
        }
    }

    const fn wrong_wire(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::WrongWire(field),
        }
    }

    const fn noncanonical(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(field),
        }
    }

    const fn invalid_utf8(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidUtf8(field),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation(amount),
        }
    }

    /// Return the structured resource failure, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Alias used by format-package adapters.
    #[must_use]
    pub const fn limit_kind(&self) -> Option<DecodeLimit> {
        self.resource_limit()
    }

    /// Return the selected duplicate field name, if any.
    #[must_use]
    pub const fn duplicate_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::Duplicate(field) => Some(field),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Plain(message) => formatter.write_str(message),
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "movie properties input has {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "movie properties visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "movie properties requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "movie properties nesting {observed} exceeds maximum {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "movie properties requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "movie properties retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "movie properties requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Output { observed, maximum }) => write!(
                formatter,
                "movie properties output has {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Duplicate(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::WrongWire(field) => write!(formatter, "wrong wire type for {field}"),
            DecodeErrorKind::NonCanonical(field) => {
                write!(
                    formatter,
                    "non-canonical protobuf representation for {field}"
                )
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "invalid UTF-8 in {field}"),
            DecodeErrorKind::Projection => {
                formatter.write_str("movie properties strict scan disagrees with Buffa projection")
            },
            DecodeErrorKind::Allocation(amount) => {
                write!(formatter, "movie properties cannot allocate {amount} bytes")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(error),
        }
    }
}

/// Borrowed semantic properties from one MovieArchive payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MoviePropertiesSnapshot<'source> {
    hyperlink: Option<&'source str>,
    locked: Option<bool>,
    aspect_ratio_locked: Option<bool>,
    accessibility_description: Option<&'source str>,
}

impl<'source> MoviePropertiesSnapshot<'source> {
    /// Return the explicitly encoded hyperlink, preserving absence.
    #[must_use]
    pub const fn hyperlink(self) -> Option<&'source str> {
        self.hyperlink
    }

    /// Alias for the semantic package vocabulary.
    #[must_use]
    pub const fn hyperlink_url(self) -> Option<&'source str> {
        self.hyperlink
    }

    /// Return the explicitly encoded lock state, preserving absence.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Return the explicitly encoded aspect-ratio lock state.
    #[must_use]
    pub const fn aspect_ratio_locked(self) -> Option<bool> {
        self.aspect_ratio_locked
    }

    /// Return the explicitly encoded accessibility description.
    #[must_use]
    pub const fn accessibility_description(self) -> Option<&'source str> {
        self.accessibility_description
    }
}

/// Alias emphasizing that this is the selected drawable edge.
pub type MovieDrawablePropertiesSnapshot<'source> = MoviePropertiesSnapshot<'source>;

/// One optional source-preserving property update.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PropertyUpdate<T> {
    /// Preserve the complete source field span and presence.
    Preserve,
    /// Replace or append one canonical field value.
    Set(T),
    /// Remove the field when present.
    Clear,
}

impl<T> PropertyUpdate<T> {
    /// Construct a preserve update.
    #[must_use]
    pub const fn preserve() -> Self {
        Self::Preserve
    }

    /// Construct a set update.
    #[must_use]
    pub const fn set(value: T) -> Self {
        Self::Set(value)
    }

    /// Construct a clear update.
    #[must_use]
    pub const fn clear() -> Self {
        Self::Clear
    }
}

/// Requested replacement for the four selected drawable properties.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MoviePropertiesWrite<'value> {
    hyperlink: PropertyUpdate<&'value str>,
    locked: PropertyUpdate<bool>,
    aspect_ratio_locked: PropertyUpdate<bool>,
    accessibility_description: PropertyUpdate<&'value str>,
}

impl<'value> MoviePropertiesWrite<'value> {
    /// Construct an exact replacement. `None` clears a field, while
    /// `Some(false)` preserves an explicit false rather than collapsing it
    /// into absence.
    #[must_use]
    pub fn new(
        hyperlink: Option<&'value str>,
        locked: Option<bool>,
        aspect_ratio_locked: Option<bool>,
        accessibility_description: Option<&'value str>,
    ) -> Self {
        Self {
            hyperlink: option_update(hyperlink),
            locked: option_update(locked),
            aspect_ratio_locked: option_update(aspect_ratio_locked),
            accessibility_description: option_update(accessibility_description),
        }
    }

    /// Alias for [`Self::new`] using the semantic package vocabulary.
    #[must_use]
    pub fn from_values(
        hyperlink_url: Option<&'value str>,
        locked: Option<bool>,
        aspect_ratio_locked: Option<bool>,
        accessibility_description: Option<&'value str>,
    ) -> Self {
        Self::new(
            hyperlink_url,
            locked,
            aspect_ratio_locked,
            accessibility_description,
        )
    }

    /// Construct a write that preserves every selected field.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            hyperlink: PropertyUpdate::Preserve,
            locked: PropertyUpdate::Preserve,
            aspect_ratio_locked: PropertyUpdate::Preserve,
            accessibility_description: PropertyUpdate::Preserve,
        }
    }

    /// Replace the hyperlink, or clear it when `None` is supplied.
    #[must_use]
    pub fn with_hyperlink(mut self, value: Option<&'value str>) -> Self {
        self.hyperlink = option_update(value);
        self
    }

    /// Alias using the format-package property name.
    #[must_use]
    pub fn with_hyperlink_url(self, value: Option<&'value str>) -> Self {
        self.with_hyperlink(value)
    }

    /// Replace the lock state, or clear it when `None` is supplied.
    #[must_use]
    pub fn with_locked(mut self, value: Option<bool>) -> Self {
        self.locked = option_update(value);
        self
    }

    /// Replace the aspect-ratio lock state, or clear it when `None` is supplied.
    #[must_use]
    pub fn with_aspect_ratio_locked(mut self, value: Option<bool>) -> Self {
        self.aspect_ratio_locked = option_update(value);
        self
    }

    /// Replace the accessibility description, or clear it when `None` is supplied.
    #[must_use]
    pub fn with_accessibility_description(mut self, value: Option<&'value str>) -> Self {
        self.accessibility_description = option_update(value);
        self
    }

    /// Set an explicit hyperlink.
    #[must_use]
    pub const fn set_hyperlink(mut self, value: &'value str) -> Self {
        self.hyperlink = PropertyUpdate::Set(value);
        self
    }

    /// Clear the hyperlink.
    #[must_use]
    pub const fn clear_hyperlink(mut self) -> Self {
        self.hyperlink = PropertyUpdate::Clear;
        self
    }

    /// Set an explicit lock state.
    #[must_use]
    pub const fn set_locked(mut self, value: bool) -> Self {
        self.locked = PropertyUpdate::Set(value);
        self
    }

    /// Clear the lock state.
    #[must_use]
    pub const fn clear_locked(mut self) -> Self {
        self.locked = PropertyUpdate::Clear;
        self
    }

    /// Set an explicit aspect-ratio lock state.
    #[must_use]
    pub const fn set_aspect_ratio_locked(mut self, value: bool) -> Self {
        self.aspect_ratio_locked = PropertyUpdate::Set(value);
        self
    }

    /// Clear the aspect-ratio lock state.
    #[must_use]
    pub const fn clear_aspect_ratio_locked(mut self) -> Self {
        self.aspect_ratio_locked = PropertyUpdate::Clear;
        self
    }

    /// Set an explicit accessibility description.
    #[must_use]
    pub const fn set_accessibility_description(mut self, value: &'value str) -> Self {
        self.accessibility_description = PropertyUpdate::Set(value);
        self
    }

    /// Clear the accessibility description.
    #[must_use]
    pub const fn clear_accessibility_description(mut self) -> Self {
        self.accessibility_description = PropertyUpdate::Clear;
        self
    }

    /// Set all four updates explicitly, retaining per-field presence control.
    #[must_use]
    pub const fn with_updates(
        hyperlink: PropertyUpdate<&'value str>,
        locked: PropertyUpdate<bool>,
        aspect_ratio_locked: PropertyUpdate<bool>,
        accessibility_description: PropertyUpdate<&'value str>,
    ) -> Self {
        Self {
            hyperlink,
            locked,
            aspect_ratio_locked,
            accessibility_description,
        }
    }
}

/// Alias emphasizing that this is the selected drawable edge.
pub type MovieDrawablePropertiesWrite<'value> = MoviePropertiesWrite<'value>;

const fn option_update<T: Copy>(value: Option<T>) -> PropertyUpdate<T> {
    match value {
        Some(value) => PropertyUpdate::Set(value),
        None => PropertyUpdate::Clear,
    }
}

/// Exact source accounting for a successful decode or prepare pass.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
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
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

#[cfg(test)]
mod tests;
