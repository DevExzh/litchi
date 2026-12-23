//! Strict source-preserving projection for Keynote chart value-axis settings.
//!
//! The native settings live in fields 4, 5, 6, 8, 17, and 18 of
//! `TSCH.Generated.ChartAxisNonStyleArchive`.  This module owns no chart
//! lookup or package transaction.  It first walks the complete protobuf wire
//! tree with a finite, canonical policy, then forces a hidden borrowed Buffa
//! view as an independent semantic cross-check.  Rewrites use the
//! preflighted source spans as their preservation authority; generated Buffa
//! values are never re-encoded and never escape this crate.

use std::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod model;
pub use model::{
    AxisValueBound, AxisValueBounds, AxisValueSettings, AxisValueSettingsSnapshot,
    AxisValueSettingsWrite, AxisValueSteps, Scale, ValueAxisSemanticError,
};
use model::{ComponentUpdate, ScaleUpdate};

mod rewrite;
pub use rewrite::{
    PreparedAxisValueSettingsRewrite, prepare_axis_value_settings_rewrite,
    rewrite_axis_value_settings, rewrite_axis_value_settings_extension,
    rewrite_axis_value_settings_with_report,
};

mod read;
use read::{INDEX_FIELD_COUNT, decode_with_budget, selected_field_name, selected_slot};
pub use read::{
    decode_axis_value_settings, decode_axis_value_settings_extension,
    decode_axis_value_settings_with_report,
};

mod limits;
use limits::{
    Budget, check_decode_report_limits, check_execution_limits, check_option_execution_limits,
    checked_scale, field_size_overflow, finite_hard_message_limit, output_size_overflow,
    resource_error, retained_size_overflow, validate_decode_input, work_size_overflow,
};

mod wire;
use wire::{
    FieldSpan, ParseItem, SpanIndex, next_strict_field, parse_strict_field, require_canonical_f64,
    require_canonical_i32,
};

const CHART_AXIS_VALUE_DECADES_FIELD: u32 = 4;
const CHART_AXIS_VALUE_MAJOR_STEPS_FIELD: u32 = 5;
const CHART_AXIS_VALUE_MINOR_STEPS_FIELD: u32 = 6;
const CHART_AXIS_VALUE_SCALE_FIELD: u32 = 8;
const CHART_AXIS_VALUE_MAXIMUM_FIELD: u32 = 17;
const CHART_AXIS_VALUE_MINIMUM_FIELD: u32 = 18;
const MAX_RECURSION_LIMIT: u32 = 64;
const ROOT_DEPTH: u32 = 1;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;

/// Exact resource ceilings for one decode or prepared rewrite.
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
    /// Construct explicit finite wire and execution limits.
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
            max_allocations: max_message_bytes,
            max_retained_bytes: max_message_bytes,
            max_scratch_bytes: max_message_bytes,
        }
    }

    /// Build finite limits derived from one source length.
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        let fields = checked_scale(bytes, 16)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT);
        let work = checked_scale(bytes, 32)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT);
        let retained = checked_scale(bytes, 2)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT);
        Self::new(bytes, fields.max(1), work.max(1), 8)
            .with_max_allocations(
                bytes
                    .checked_add(8)
                    .unwrap_or(MAX_AUTOMATIC_LIMIT)
                    .min(MAX_AUTOMATIC_LIMIT),
            )
            .with_max_retained_bytes(retained.max(bytes))
            .with_max_scratch_bytes(bytes)
    }

    /// Replace output bytes ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace allocation ceiling.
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

    /// Replace field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace recursion ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(self.max_message_bytes)
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Exact resource consumption from one decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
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

/// Exact prepared rewrite requirements.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Convert requirements to exact execution ceilings.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    /// Alias for [`Self::exact`].
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-provided ceilings checked before candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub allocations: usize,
    pub retained_bytes: usize,
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
}

/// Candidate bytes produced by one prepared rewrite.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    output: Vec<u8>,
    report: RewriteReport,
}

impl RewriteOutput {
    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.output
    }

    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.output
    }

    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.output
    }

    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Exact complete execution accounting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    changed: bool,
}

impl RewriteReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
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

    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Message bytes exceeded their ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Field visits exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate strict/Buffa work exceeded its ceiling.
    Work { observed: usize, maximum: usize },
    /// Candidate bytes exceeded their ceiling.
    Output { observed: usize, maximum: usize },
    /// Protobuf nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Prepared logical allocations exceeded their ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Retained source plus candidate bytes exceeded their ceiling.
    Retained { observed: usize, maximum: usize },
    /// Candidate scratch bytes exceeded their ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// Failure from strict preflight or the private Buffa projection.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(DecodeLimit),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    MissingNested(&'static str),
    NonFinite(&'static str),
    InvertedBounds,
    InvalidStep(&'static str),
    Projection,
    Allocation { amount: usize },
}

impl DecodeError {
    /// Return the duplicated singular field, if any.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the canonical-wire failure reason, if any.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return a typed resource failure, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the failed allocation size, if any.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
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

    const fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingNested(field),
        }
    }

    const fn nonfinite(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonFinite(field),
        }
    }

    const fn invalid_step(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidStep(field),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Output { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings output has {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings nesting {observed} exceeds maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "Keynote chart value-axis settings requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::DuplicateSingular(field) => write!(formatter, "duplicate singular field {field}"),
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::MissingNested(field) => write!(formatter, "{field} is missing its numeric value"),
            DecodeErrorKind::NonFinite(field) => write!(formatter, "{field} is not finite"),
            DecodeErrorKind::InvertedBounds => formatter.write_str("chart value-axis minimum exceeds maximum"),
            DecodeErrorKind::InvalidStep(field) => write!(formatter, "invalid chart value-axis {field} step count"),
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote chart value-axis settings strict preflight disagrees with the Buffa projection",
            ),
            DecodeErrorKind::Allocation { amount } => {
                write!(formatter, "cannot allocate {amount} bytes for chart value-axis settings")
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

#[cfg(test)]
mod tests;
