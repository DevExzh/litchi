//! Bounded, source-preserving geometry and drawable-property projection.
//!
//! The focused Pages, Numbers, and Keynote crates all edit the same small
//! native edge: a `TSD.DrawableArchive` geometry plus four user-facing
//! properties.  This module owns the wire policy for that edge.  It accepts
//! only the direct drawable payload; each format package is responsible for
//! selecting its shape object and splicing the returned bytes into the
//! surrounding `ShapeInfoArchive` or media archive.
//!
//! The semantic values are intentionally neutral.  Buffa lazy views are used
//! as a bounded ingress cross-check, while the caller-owned source bytes stay
//! authoritative for every rewrite.  Unknown fields, field order, and raw
//! nested payloads therefore survive a geometry or property edit.

use std::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod model;
pub use model::{
    DrawablePropertiesSnapshot, DrawablePropertiesWrite, DrawableSnapshot, FieldUpdate,
    GeometrySnapshot, GeometryWrite, Point, Size,
};

mod wire;
use wire::{
    Budget, GeometryScan, NestedFixed, ParsedField, Scan, canonical_bool, canonical_u32, fixed32,
    optional_known, parse_message, payload, require_wire, stream_message, unique_known,
    validate_input,
};

mod read;
use read::{scan_drawable, stream_drawable};

mod limits;
use limits::{
    check_execution_limits, requirements_for, semantic_change, validate_geometry_write,
    validate_properties_write,
};

mod rewrite;
#[cfg(test)]
use rewrite::{
    append_bool_absent, append_fixed32_field, append_length_delimited_prefix, append_string_absent,
    append_u32_field, push_varint,
};
use rewrite::{build_output, geometry_adds_field, measure_output, varint_len};

const GEOMETRY_FIELD: u32 = 1;
const HYPERLINK_FIELD: u32 = 4;
const LOCKED_FIELD: u32 = 5;
const ASPECT_RATIO_LOCKED_FIELD: u32 = 7;
const ACCESSIBILITY_DESCRIPTION_FIELD: u32 = 8;

const POSITION_FIELD: u32 = 1;
const SIZE_FIELD: u32 = 2;
const FLAGS_FIELD: u32 = 3;
const ANGLE_FIELD: u32 = 4;

const POINT_X_FIELD: u32 = 1;
const POINT_Y_FIELD: u32 = 2;
const SIZE_WIDTH_FIELD: u32 = 1;
const SIZE_HEIGHT_FIELD: u32 = 2;
const MAX_RECURSION: u32 = 64;
const BUFFA_LOGICAL_ALLOCATIONS_PER_TRAVERSAL: usize = 1;
const OUTPUT_ALLOCATIONS: usize = 1;
const MAX_MESSAGE_BYTES: usize = 512 * 1024 * 1024;

/// Finite limits for one direct `TSD.DrawableArchive` payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct an explicit source/field/work/nesting policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes: max_input_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Construct a bounded policy from one source slice.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(16).max(1),
            bytes.saturating_mul(64).max(1),
            16,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).max(1))
        .with_max_allocations(bytes.saturating_mul(16).max(16))
        .with_max_retained_bytes(bytes.saturating_mul(32).max(1))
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
        self.max_input_bytes = maximum;
        self
    }

    /// Alias using the message-oriented name used by sibling codecs.
    #[must_use]
    pub const fn with_max_message_bytes(self, maximum: usize) -> Self {
        self.with_max_input_bytes(maximum)
    }

    /// Replace the candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace field and work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, fields: usize, work_bytes: usize) -> Self {
        self.max_fields = fields;
        self.max_work_bytes = work_bytes;
        self
    }

    /// Replace the nesting ceiling.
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

    /// Replace the retained-byte ceiling.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace the parser scratch ceiling.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Return the input ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Alias using the message-oriented name used by sibling codecs.
    #[must_use]
    pub const fn max_message_bytes(self) -> usize {
        self.max_input_bytes()
    }

    /// Return the output ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Return the field ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Return the work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            // Unknown fields remain source-owned. Buffa skips them without
            // retaining a second unknown-field buffer under this setting.
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Resource axis rejected by a strict scan or prepared execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Input source bytes.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate output bytes.
    OutputBytes { observed: usize, maximum: usize },
    /// Visited protobuf fields.
    Fields { observed: usize, maximum: usize },
    /// Wire work bytes.
    Work { observed: usize, maximum: usize },
    /// Nested message depth.
    Nesting { observed: u32, maximum: u32 },
    /// Logical staging allocations.
    Allocations { observed: usize, maximum: usize },
    /// Source/candidate bytes retained together.
    Retained { observed: usize, maximum: usize },
    /// Parser scratch bytes.
    Scratch { observed: usize, maximum: usize },
}

/// Strict shape-property codec failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Plain(&'static str),
    Limit(DecodeLimit),
    Allocation(&'static str),
    InvalidUtf8(&'static str),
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

    const fn allocation(resource: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation(resource),
        }
    }

    const fn invalid_utf8(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidUtf8(field),
        }
    }

    /// Return the resource failure, when this is a bounded refusal.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Alias used by focused package adapters.
    #[must_use]
    pub const fn limit_kind(&self) -> Option<DecodeLimit> {
        self.resource_limit()
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            DecodeErrorKind::Plain(message) => formatter.write_str(message),
            DecodeErrorKind::Allocation(resource) => {
                write!(
                    formatter,
                    "shape properties allocation failed for {resource}"
                )
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "invalid UTF-8 in {field}"),
            DecodeErrorKind::Limit(DecodeLimit::InputBytes { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties input bytes {observed} exceed {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::OutputBytes { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties output bytes {observed} exceed {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties fields {observed} exceed {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties work {observed} exceeds {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties nesting {observed} exceeds {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Allocations { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties allocations {observed} exceed {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Retained { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties retained bytes {observed} exceed {maximum}"
                )
            },
            DecodeErrorKind::Limit(DecodeLimit::Scratch { observed, maximum }) => {
                write!(
                    formatter,
                    "shape properties scratch bytes {observed} exceed {maximum}"
                )
            },
        }
    }
}

impl std::error::Error for DecodeError {}

/// Exact successful scan accounting.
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
    /// Source bytes visited.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Alias for [`Self::input_bytes`].
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
    }

    /// Visited fields.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Charged wire work.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested message depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical allocations admitted by the scan.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the report's operation.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Parser scratch bytes reserved by the scan.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Exact resource requirements for a prepared rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate visited fields.
    pub fields: usize,
    /// Aggregate wire work.
    pub work_bytes: usize,
    /// Maximum nested depth.
    pub max_depth: u32,
    /// Logical allocations.
    pub allocations: usize,
    /// Source/candidate retained bytes.
    pub retained_bytes: usize,
    /// Scratch bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Use exact requirements as execution ceilings.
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

/// Caller-supplied ceilings replayed before output allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    /// Candidate output ceiling.
    pub output_bytes: usize,
    /// Field ceiling.
    pub fields: usize,
    /// Work ceiling.
    pub work_bytes: usize,
    /// Maximum depth.
    pub max_depth: u32,
    /// Allocation ceiling.
    pub allocations: usize,
    /// Retained-byte ceiling.
    pub retained_bytes: usize,
    /// Scratch-byte ceiling.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Use exact prepared requirements as execution ceilings.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Replace the output ceiling.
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

    /// Replace the work ceiling.
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    /// Replace the maximum-depth ceiling.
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

/// Exact successful rewrite accounting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    requirements: RewriteExecutionRequirements,
    changed: bool,
}

impl RewriteReport {
    /// Source bytes retained for the rewrite.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Alias for [`Self::input_bytes`].
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
    }

    /// Return candidate output bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.requirements.output_bytes
    }

    /// Return the aggregate field count.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.requirements.fields
    }

    /// Return aggregate work bytes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.requirements.work_bytes
    }

    /// Return the maximum nested message depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.requirements.max_depth
    }

    /// Return logical allocations admitted by the rewrite.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.requirements.allocations
    }

    /// Return source/candidate retained bytes.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.requirements.retained_bytes
    }

    /// Return parser/output scratch bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.requirements.scratch_bytes
    }

    /// Return whether the semantic rewrite changed any selected field.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    /// Return the full exact requirements.
    #[must_use]
    pub const fn requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }
}

/// Candidate bytes plus exact rewrite accounting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    bytes: Vec<u8>,
    report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow candidate bytes.
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// Alias for [`Self::bytes`].
    #[must_use]
    pub fn output(&self) -> &[u8] {
        self.bytes()
    }

    /// Alias for [`Self::bytes`].
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        self.bytes()
    }

    /// Consume the output and return candidate bytes.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    /// Alias for [`Self::into_bytes`].
    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.into_bytes()
    }

    /// Return rewrite accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }

    /// Return whether the candidate differs semantically from the source.
    #[must_use]
    pub const fn changed(&self) -> bool {
        self.report.changed
    }
}

/// Prepared rewrite retaining only borrowed source spans and typed requests.
#[derive(Debug)]
pub struct PreparedShapePropertiesRewrite<'source, 'value> {
    source: &'source [u8],
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'value>,
    scan: Scan<'source>,
    requirements: RewriteExecutionRequirements,
    changed: bool,
}

impl<'source, 'value> PreparedShapePropertiesRewrite<'source, 'value> {
    /// Return strict source accounting captured during preparation.
    #[must_use]
    pub fn prepare_report(&self) -> DecodeReport {
        self.scan.report(self.source.len())
    }

    /// Return exact resources needed by execution.
    #[must_use]
    pub const fn requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Alias matching sibling prepared-codec APIs.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements()
    }

    /// Execute after replaying all requirements against one aggregate ledger.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError::allocation("rewrite output"))?;
        build_output(
            self.source,
            &self.scan,
            self.geometry,
            self.properties,
            &mut output,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::plain(
                "shape properties rewrite output measurement disagreed with execution",
            ));
        }
        Ok(RewriteOutput {
            bytes: output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                requirements: self.requirements,
                changed: self.changed,
            },
        })
    }
}

/// Decode one direct drawable archive.
pub fn decode_drawable_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DrawableSnapshot<'_>, DecodeError> {
    Ok(decode_drawable_archive_with_report(source, options)?.0)
}

/// Decode a drawable and return exact bounded accounting.
pub fn decode_drawable_archive_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DrawableSnapshot<'_>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new();
    let snapshot = stream_drawable(source, options, &mut budget)?;
    let accounting = budget.accounting();
    Ok((
        snapshot,
        DecodeReport {
            input_bytes: source.len(),
            fields: accounting.fields,
            work_bytes: accounting.work_bytes,
            max_depth: accounting.max_depth,
            allocations: accounting.allocations,
            retained_bytes: source.len(),
            scratch_bytes: accounting.scratch_bytes,
        },
    ))
}

/// Prepare a source-preserving direct drawable rewrite.
pub fn prepare_drawable_archive_rewrite<'source, 'value>(
    source: &'source [u8],
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'value>,
    options: DecodeOptions,
) -> Result<PreparedShapePropertiesRewrite<'source, 'value>, DecodeError> {
    validate_input(source, options)?;
    validate_geometry_write(geometry)?;
    validate_properties_write(properties)?;
    let scan = scan_drawable(source, options)?;
    let output_bytes = measure_output(source, &scan, geometry, properties, options)?;
    let changed = semantic_change(&scan, geometry, properties);
    let requirements = requirements_for(source, &scan, output_bytes, options)?;
    Ok(PreparedShapePropertiesRewrite {
        source,
        geometry,
        properties,
        scan,
        requirements,
        changed,
    })
}

/// Rewrite one direct drawable archive with exact source/output admission.
pub fn rewrite_drawable_archive(
    source: &[u8],
    geometry: GeometryWrite,
    properties: DrawablePropertiesWrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_drawable_archive_rewrite(source, geometry, properties, options)?;
    let limits = prepared.requirements().exact();
    prepared.execute(limits)
}

#[cfg(test)]
mod tests;
