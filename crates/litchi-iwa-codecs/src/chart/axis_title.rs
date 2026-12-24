//! Strict borrowed projection for the Keynote chart-axis-title generated extension.
//!
//! The selected payload is only the generated `ChartAxisNonStyleArchive`
//! scalar pairs: fields 13/15 for the category axis and 14/16 for the value
//! axis. The outer
//! `TSCH.ChartAxisNonStyleArchive` envelope, chart graph, unrelated generated
//! fields, and unknown source bytes remain caller-owned. This module performs
//! only a borrowed projection and a wire-local rewrite; it never performs a
//! chart lookup or archive transaction.

use std::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
use read::{Budget, decode_axis_title_with_budget, hard_message_maximum, validate_decode_input};
pub use read::{
    decode_axis_title, decode_axis_title_extension, decode_axis_title_text,
    decode_axis_title_with_report, decode_axis_titles, decode_axis_titles_with_report,
    decode_visible_axis_title,
};

mod rewrite;
#[cfg(test)]
use rewrite::reserve_output;
pub use rewrite::{
    PreparedAxisTitleRewrite, prepare_axis_title_rewrite, rewrite_axis_title,
    rewrite_axis_title_extension, rewrite_axis_title_with_report,
};

#[path = "title_wire.rs"]
mod wire;
use wire::{ParseItem, next_strict_field, parse_strict_field, require_canonical_bool};

const CHART_AXIS_CATEGORY_VISIBLE_FIELD: u32 = 13;
const CHART_AXIS_VALUE_VISIBLE_FIELD: u32 = 14;
const CHART_AXIS_CATEGORY_TEXT_FIELD: u32 = 15;
const CHART_AXIS_VALUE_TEXT_FIELD: u32 = 16;
const ROOT_DEPTH: u32 = 1;
const MAX_RECURSION_LIMIT: u32 = 64;

/// Finite limits for one generated chart-axis-title extension payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
    max_title_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Build an explicit bytes/fields/work/nesting policy.
    ///
    /// The output and title ceilings default to the source byte ceiling and
    /// can be replaced independently with the builder methods below. Decode
    /// output bytes count borrowed title UTF-8 bytes; rewrite output bytes
    /// count the candidate payload and preserve unknown source spans.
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
            max_title_bytes: max_message_bytes,
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Build conservative finite limits from one known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.checked_mul(4).unwrap_or(usize::MAX).max(1),
            bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
            8,
        )
        .with_max_allocations(1)
        .with_max_retained_bytes(bytes.saturating_mul(2))
        .with_max_scratch_bytes(bytes)
    }

    /// Replace the aggregate output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the selected title UTF-8 byte ceiling.
    #[must_use]
    pub const fn with_max_title_bytes(mut self, maximum: usize) -> Self {
        self.max_title_bytes = maximum;
        self
    }

    /// Compatibility spelling for callers that call the selected value text.
    #[must_use]
    pub const fn with_max_text_bytes(self, maximum: usize) -> Self {
        self.with_max_title_bytes(maximum)
    }

    /// Replace the logical allocation ceiling for prepared execution.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace the peak retained-byte ceiling for prepared execution.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace the scratch-byte ceiling for prepared execution.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Construct all six finite ceilings explicitly.
    #[must_use]
    pub const fn with_output_and_title_limits(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_output_bytes: usize,
        max_title_bytes: usize,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_output_bytes,
            max_title_bytes,
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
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

/// Borrowed semantic facts from one generated chart-axis-title extension.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AxisTitleSnapshot<'source> {
    title_visible: Option<bool>,
    title: Option<&'source str>,
    value_title_visible: Option<bool>,
    value_title: Option<&'source str>,
    raw: &'source [u8],
}

impl<'source> AxisTitleSnapshot<'source> {
    /// Optional native field 13, preserving proto2 presence.
    #[must_use]
    pub const fn title_visible(self) -> Option<bool> {
        self.title_visible
    }

    /// Alias for [`Self::title_visible`].
    #[must_use]
    pub const fn show_title(self) -> Option<bool> {
        self.title_visible
    }

    /// Optional native field 15 borrowed directly from the source payload.
    #[must_use]
    pub const fn title(self) -> Option<&'source str> {
        self.title
    }

    /// Optional native field 14, preserving proto2 presence.
    #[must_use]
    pub const fn value_title_visible(self) -> Option<bool> {
        self.value_title_visible
    }

    /// Optional native field 16 borrowed directly from the source payload.
    #[must_use]
    pub const fn value_title(self) -> Option<&'source str> {
        self.value_title
    }

    /// Return the title only when field 13 explicitly enables it.
    ///
    /// A visible title with an absent field 15 follows the native empty-title
    /// default and returns `Some("")` without allocating.
    #[must_use]
    pub fn visible_title(self, kind: AxisTitleKind) -> Option<&'source str> {
        let (visible, title) = match kind {
            AxisTitleKind::Category => (self.title_visible, self.title),
            AxisTitleKind::Value => (self.value_title_visible, self.value_title),
        };
        (visible == Some(true)).then(|| title.unwrap_or_default())
    }

    /// Return the exact caller-owned bytes that were preflighted.
    ///
    /// The projection never rewrites, normalizes, or stores unknown fields;
    /// callers can retain this slice as their lossless preservation value.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AxisTitleKind {
    /// Category (x) axis, represented by fields 13 and 15.
    Category,
    /// Value (y) axis, represented by fields 14 and 16.
    Value,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum AxisTitleUpdate<'title> {
    Preserve,
    Replace {
        visible: Option<bool>,
        title: Option<&'title str>,
    },
}

/// Requested presence-preserving values for a generated chart-axis-title rewrite.
///
/// This is intentionally a wire-level update only. It does not locate a
/// chart, resolve a `chart_non_style` reference, or validate a chart graph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AxisTitleWrite<'title> {
    category: AxisTitleUpdate<'title>,
    value: AxisTitleUpdate<'title>,
}

impl<'title> AxisTitleWrite<'title> {
    /// Build a requested proto2 presence/value pair.
    #[must_use]
    pub const fn new(title_visible: Option<bool>, title: Option<&'title str>) -> Self {
        Self {
            category: AxisTitleUpdate::Replace {
                visible: title_visible,
                title,
            },
            value: AxisTitleUpdate::Preserve,
        }
    }

    /// Start a source-preserving rewrite with neither axis selected.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            category: AxisTitleUpdate::Preserve,
            value: AxisTitleUpdate::Preserve,
        }
    }

    /// Set or clear one axis title while preserving the opposite axis.
    ///
    /// `Some(text)` writes an explicitly visible title and `None` writes an
    /// explicitly hidden title with its text field removed.
    #[must_use]
    pub const fn with_title(mut self, kind: AxisTitleKind, title: Option<&'title str>) -> Self {
        let update = AxisTitleUpdate::Replace {
            visible: Some(title.is_some()),
            title,
        };
        match kind {
            AxisTitleKind::Category => self.category = update,
            AxisTitleKind::Value => self.value = update,
        }
        self
    }

    /// Requested field-13 presence/value.
    #[must_use]
    pub const fn title_visible(self) -> Option<bool> {
        match self.category {
            AxisTitleUpdate::Preserve => None,
            AxisTitleUpdate::Replace { visible, .. } => visible,
        }
    }

    /// Requested field-15 UTF-8 title.
    #[must_use]
    pub const fn title(self) -> Option<&'title str> {
        match self.category {
            AxisTitleUpdate::Preserve => None,
            AxisTitleUpdate::Replace { title, .. } => title,
        }
    }
}

/// Exact finite consumption of one generated-extension rewrite.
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
    /// Input payload bytes inspected before the rewrite.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate payload bytes published by the wire-level rewrite.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Strict field visits from source preflight, rewrite sizing/emission, and
    /// (when changed) candidate readback.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-plus-Buffa work charged for the complete decode or
    /// rewrite transaction.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum source nesting observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations required by execution.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Peak bytes retained by source plus candidate output.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Reserved candidate staging bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether at least one selected field changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Exact resource consumption from one successful decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    output_bytes: usize,
    title_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    /// Input bytes inspected by the strict preflight.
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

    /// Maximum protobuf nesting depth observed during strict traversal.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Aggregate borrowed UTF-8 bytes charged for both axis titles.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate UTF-8 bytes in fields 15 and 16.
    #[must_use]
    pub const fn title_bytes(self) -> usize {
        self.title_bytes
    }

    /// Logical allocations performed by the borrowed decode.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained for the borrowed snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Scratch bytes retained by the borrowed decode.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Exact requirements computed by rewrite preparation.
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
    /// Convert exact requirements into exact execution ceilings.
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

/// Caller-provided ceilings checked before prepared output allocation.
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

/// Candidate bytes and exact prepared execution report.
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

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source or configured Buffa message bytes exceeded the ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Encoded field visits exceeded the ceiling.
    Fields { observed: usize, maximum: usize },
    /// Strict-plus-Buffa work exceeded the ceiling.
    Work { observed: usize, maximum: usize },
    /// Borrowed semantic output exceeded the ceiling.
    Output { observed: usize, maximum: usize },
    /// Aggregate field-15/16 title bytes exceeded the ceiling.
    Title { observed: usize, maximum: usize },
    /// Configured or traversed protobuf nesting exceeded the ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Logical prepared-execution allocations exceeded the ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Peak retained bytes exceeded the ceiling.
    Retained { observed: usize, maximum: usize },
    /// Scratch staging bytes exceeded the ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// The byte/nesting subset of [`DecodeLimit`] used by older focused codecs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// Source/configured message bytes exceeded the ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Configured/traversed nesting exceeded the ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Failure from strict chart-axis-title preflight or the hidden Buffa view.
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
    InvalidUtf8(&'static str),
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    OutputLimit { observed: usize, maximum: usize },
    TitleLimit { observed: usize, maximum: usize },
    Allocation { amount: usize },
    Projection,
}

impl DecodeError {
    /// Return the duplicated singular field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the stable canonical-wire failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return the rejected UTF-8 field, when applicable.
    #[must_use]
    pub const fn invalid_utf8_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::InvalidUtf8(field) => Some(field),
            _ => None,
        }
    }

    /// Return the exact field-limit observation, when applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::FieldLimit { observed, maximum } => Some((observed, maximum)),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the exact work-limit observation, when applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::WorkLimit { observed, maximum } => Some((observed, maximum)),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the exact output-limit observation, when applicable.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::OutputLimit { observed, maximum }
            | DecodeErrorKind::Resource(DecodeLimit::Output { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the exact title-limit observation, when applicable.
    #[must_use]
    pub const fn title_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::TitleLimit { observed, maximum }
            | DecodeErrorKind::Resource(DecodeLimit::Title { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return the requested output allocation, when it could not be reserved.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the typed finite resource failure, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            DecodeErrorKind::FieldLimit { observed, maximum } => {
                Some(DecodeLimit::Fields { observed, maximum })
            },
            DecodeErrorKind::WorkLimit { observed, maximum } => {
                Some(DecodeLimit::Work { observed, maximum })
            },
            DecodeErrorKind::OutputLimit { observed, maximum } => {
                Some(DecodeLimit::Output { observed, maximum })
            },
            DecodeErrorKind::TitleLimit { observed, maximum } => {
                Some(DecodeLimit::Title { observed, maximum })
            },
            _ => None,
        }
    }

    /// Return the byte/nesting resource failure used by the caption codec.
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

    const fn duplicate_singular(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn invalid_utf8(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidUtf8(field),
        }
    }

    const fn field_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::FieldLimit { observed, maximum },
        }
    }

    const fn work_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::WorkLimit { observed, maximum },
        }
    }

    const fn output_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::OutputLimit { observed, maximum },
        }
    }

    const fn title_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::TitleLimit { observed, maximum },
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
                "Keynote chart-axis-title projection byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Keynote chart-axis-title projection nesting limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum })
            | DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Keynote chart-axis-title projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum })
            | DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Keynote chart-axis-title projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Output { observed, maximum })
            | DecodeErrorKind::OutputLimit { observed, maximum } => write!(
                formatter,
                "Keynote chart-axis-title projection produced {observed} output bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Title { observed, maximum })
            | DecodeErrorKind::TitleLimit { observed, maximum } => write!(
                formatter,
                "Keynote chart-axis-title projection title has {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "Keynote chart-axis-title rewrite requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "Keynote chart-axis-title rewrite retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "Keynote chart-axis-title rewrite requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate Keynote chart-axis-title output for {amount} bytes"
            ),
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "{field} is invalid UTF-8"),
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote chart-axis-title strict preflight disagrees with the Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge => Self {
                kind: DecodeErrorKind::Resource(DecodeLimit::Bytes {
                    observed: 0,
                    maximum: 0,
                }),
            },
            buffa::DecodeError::RecursionLimitExceeded => Self {
                kind: DecodeErrorKind::Resource(DecodeLimit::Nesting {
                    observed: 0,
                    maximum: MAX_RECURSION_LIMIT,
                }),
            },
            other => Self {
                kind: DecodeErrorKind::Wire(other),
            },
        }
    }
}

#[cfg(test)]
mod tests;
