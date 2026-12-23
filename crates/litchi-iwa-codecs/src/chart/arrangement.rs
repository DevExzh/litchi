//! Strict borrowed projection for the shared iWork chart Arrange state.
//!
//! The selected path is `TSCH.ChartDrawableArchive.super` (field 1) to the
//! two optional `TSD.DrawableArchive` controls `locked` (field 5) and
//! `aspect_ratio_locked` (field 7). The chart envelope, every unrelated
//! drawable field, and all unknown source bytes remain caller-owned. This
//! module performs bounded strict preflight before forcing a hidden Buffa
//! lazy view, and rewrites only the selected source spans.

use std::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod rewrite;
#[cfg(test)]
use rewrite::reserve_output;
pub use rewrite::{
    PreparedChartArrangementRewrite, prepare_chart_arrangement_rewrite, rewrite_chart_arrangement,
    rewrite_chart_arrangement_with_report,
};

mod read;
use read::{Budget, decode_with_budget, validate_decode_input};
pub use read::{decode_chart_arrangement, decode_chart_arrangement_with_report};

#[path = "rewrite_limits.rs"]
mod limits;
use limits::{
    check_decode_report_limits, check_execution_limits, check_option_execution_limits,
    field_size_overflow, output_size_overflow, retained_size_overflow, work_size_overflow,
};

mod wire;
use wire::{ParseItem, next_strict_field, parse_strict_field, require_canonical_bool};

const CHART_DRAWABLE_SUPER_FIELD: u32 = 1;
const DRAWABLE_LOCKED_FIELD: u32 = 5;
const DRAWABLE_ASPECT_RATIO_LOCKED_FIELD: u32 = 7;
const ROOT_DEPTH: u32 = 1;
const DRAWABLE_DEPTH: u32 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;

const CHART_DRAWABLE_SUPER_NAME: &str = "TSCH.ChartDrawableArchive.super";
const DRAWABLE_LOCKED_NAME: &str = "TSD.DrawableArchive.locked";
const DRAWABLE_ASPECT_RATIO_LOCKED_NAME: &str = "TSD.DrawableArchive.aspect_ratio_locked";

/// Finite limits for one generated chart-drawable Arrange payload.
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
    /// Build explicit source, field, work, and nesting ceilings.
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

    /// Build a conservative finite policy from one known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        let fields = bytes
            .checked_mul(8)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let work = bytes
            .checked_mul(32)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let output = bytes
            .checked_mul(2)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let retained = bytes
            .checked_mul(4)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT)
            .max(bytes);
        let scratch = bytes
            .checked_mul(4)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT)
            .max(bytes);
        Self::new(bytes, fields, work, 8)
            .with_max_output_bytes(output)
            .with_max_allocations(1)
            .with_max_retained_bytes(retained)
            .with_max_scratch_bytes(scratch)
    }

    /// Replace the source/input-byte ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Compatibility spelling for callers that use input terminology.
    #[must_use]
    pub const fn with_max_input_bytes(self, maximum: usize) -> Self {
        self.with_max_message_bytes(maximum)
    }

    /// Replace the candidate output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the logical allocation ceiling.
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
}

/// Borrowed semantic facts from one chart drawable Arrange payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ChartArrangementSnapshot<'source> {
    has_super: bool,
    locked: Option<bool>,
    constrain_proportions: Option<bool>,
    drawable_raw: Option<&'source [u8]>,
    raw: &'source [u8],
}

impl<'source> ChartArrangementSnapshot<'source> {
    /// Return whether the optional chart drawable `super` envelope was present.
    #[must_use]
    pub const fn has_drawable(self) -> bool {
        self.has_super
    }

    /// Return the optional native lock value, preserving proto2 presence.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Return the effective lock value, treating absence as unlocked.
    #[must_use]
    pub const fn is_locked(self) -> bool {
        matches!(self.locked, Some(true))
    }

    /// Return the optional native aspect-ratio constraint, preserving presence.
    #[must_use]
    pub const fn constrain_proportions(self) -> Option<bool> {
        self.constrain_proportions
    }

    /// Return the effective aspect-ratio constraint, treating absence as false.
    #[must_use]
    pub const fn is_constrained(self) -> bool {
        matches!(self.constrain_proportions, Some(true))
    }

    /// Alias for [`Self::constrain_proportions`].
    #[must_use]
    pub const fn aspect_ratio_locked(self) -> Option<bool> {
        self.constrain_proportions
    }

    /// Return the exact caller-owned bytes used by this snapshot.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Requested semantic values for a chart Arrange-state rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ChartArrangementWrite {
    locked: Option<bool>,
    constrain_proportions: Option<bool>,
    preserve_absent_false: bool,
}

impl ChartArrangementWrite {
    /// Build a semantic Arrange-state request.
    ///
    /// An absent false field remains absent, while an already-present field is
    /// rewritten to the requested explicit value. Use [`Self::explicit`] when
    /// exact field presence is required.
    #[must_use]
    pub const fn new(locked: bool, constrain_proportions: bool) -> Self {
        Self {
            locked: Some(locked),
            constrain_proportions: Some(constrain_proportions),
            preserve_absent_false: true,
        }
    }

    /// Build an exact presence-aware request. `None` removes its field.
    #[must_use]
    pub const fn explicit(locked: Option<bool>, constrain_proportions: Option<bool>) -> Self {
        Self {
            locked,
            constrain_proportions,
            preserve_absent_false: false,
        }
    }

    /// Remove both selected controls while preserving the drawable envelope.
    #[must_use]
    pub const fn clear() -> Self {
        Self::explicit(None, None)
    }

    /// Return the requested lock value, including requested presence.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Return the requested aspect-ratio value, including requested presence.
    #[must_use]
    pub const fn constrain_proportions(self) -> Option<bool> {
        self.constrain_proportions
    }

    /// Return the requested effective lock value.
    #[must_use]
    pub const fn is_locked(self) -> bool {
        matches!(self.locked, Some(true))
    }

    /// Return the requested effective aspect-ratio value.
    #[must_use]
    pub const fn is_constrained(self) -> bool {
        matches!(self.constrain_proportions, Some(true))
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum NormalizedWrite {
    Preserve,
    Replace(bool),
    Clear,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct NormalizedArrangementWrite {
    locked: NormalizedWrite,
    constrain_proportions: NormalizedWrite,
}

/// Exact resource consumption from one successful decode.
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
    /// Input bytes inspected by strict preflight and Buffa.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    /// Encoded fields visited, including unknown fields and group contents.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-plus-Buffa work charged by the decoder.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum protobuf nesting observed during strict traversal.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations performed by the borrowed decoder (always zero).
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the borrowed snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Scratch bytes allocated by the borrowed decoder (always zero).
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Exact prepared rewrite requirements.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate payload bytes.
    pub output_bytes: usize,
    /// Aggregate source, emission, and candidate field visits.
    pub fields: usize,
    /// Aggregate strict-plus-Buffa work bytes.
    pub work_bytes: usize,
    /// Maximum nesting needed by the transaction.
    pub max_depth: u32,
    /// Logical candidate allocations.
    pub allocations: usize,
    /// Source plus candidate bytes retained together.
    pub retained_bytes: usize,
    /// Candidate staging bytes.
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
    /// Candidate payload bytes.
    pub output_bytes: usize,
    /// Aggregate field visits.
    pub fields: usize,
    /// Aggregate work bytes.
    pub work_bytes: usize,
    /// Maximum nesting depth.
    pub max_depth: u32,
    /// Logical allocations.
    pub allocations: usize,
    /// Source plus candidate retained bytes.
    pub retained_bytes: usize,
    /// Candidate scratch bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    /// Replace the field ceiling.
    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    /// Replace the work-byte ceiling.
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    /// Replace the maximum depth.
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    /// Replace the allocation ceiling.
    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    /// Replace the retained-byte ceiling.
    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    /// Replace the scratch-byte ceiling.
    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
}

/// Candidate bytes and the exact report from a prepared rewrite.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    output: Vec<u8>,
    report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow candidate bytes.
    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.output
    }

    /// Alias for [`Self::output`].
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.output
    }

    /// Return candidate bytes, consuming this result.
    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.output
    }

    /// Alias for [`Self::into_output`].
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.output
    }

    /// Return exact execution accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Exact complete execution accounting for one prepared rewrite.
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
    /// Source payload bytes.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate payload bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate field visits.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate work bytes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source plus candidate retained bytes.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Candidate scratch bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether candidate bytes differ from the source.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source or configured message bytes exceeded their ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Field visits exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate strict-plus-Buffa work exceeded its ceiling.
    Work { observed: usize, maximum: usize },
    /// Candidate output bytes exceeded their ceiling.
    Output { observed: usize, maximum: usize },
    /// Protobuf nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Logical allocations exceeded their ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Source plus candidate retained bytes exceeded their ceiling.
    Retained { observed: usize, maximum: usize },
    /// Candidate scratch bytes exceeded their ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// The byte/nesting subset used by older focused codecs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// Source or configured message bytes exceeded their ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Protobuf nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Failure from strict preflight or the hidden Buffa projection.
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
    Allocation { amount: usize },
    Projection,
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

    /// Return typed finite resource failure, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the byte/nesting resource failure, if any.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        match self.kind {
            DecodeErrorKind::Resource(DecodeLimit::Bytes { observed, maximum }) => {
                Some(WireResourceLimit::Bytes { observed, maximum })
            },
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => {
                Some(WireResourceLimit::Nesting { observed, maximum })
            },
            _ => None,
        }
    }

    /// Return the failed allocation amount, if any.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the field-limit observation, if any.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the work-limit observation, if any.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the output-limit observation, if any.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Resource(DecodeLimit::Output { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    const fn resource(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Resource(limit),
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

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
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
                "chart-arrangement projection byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "chart-arrangement projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "chart-arrangement projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Output { observed, maximum }) => write!(
                formatter,
                "chart-arrangement projection output has {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "chart-arrangement projection nesting {observed} exceeds maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "chart-arrangement rewrite requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "chart-arrangement rewrite retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "chart-arrangement rewrite requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate chart-arrangement output for {amount} bytes"
            ),
            DecodeErrorKind::Projection => formatter.write_str(
                "chart-arrangement strict preflight disagrees with the Buffa projection",
            ),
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
