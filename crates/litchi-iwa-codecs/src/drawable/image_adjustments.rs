//! Strict, generated-free projection and source-preserving rewrite for the
//! selected adjustment controls in `TSD.ImageArchive`.
//!
//! The complete image archive and every advanced adjustment control remain
//! caller-owned. This module validates the complete outer payload, projects
//! only image-adjustments field 14 and its public scalar controls, and keeps
//! the original bytes authoritative for rewrites.

use std::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;
use litchi_iwa_protos::buffa_image_adjustments_generated::LitchiIwaImageAdjustmentsProjection as projection;

mod scan;
#[cfg(test)]
use scan::ParsedField;
use scan::{
    ArchiveScan, NestedScan, ParseAccounting, parsed_fields_reservation, parsed_fields_scratch,
    scan_source_parts, scan_source_parts_with_storage, varint_len,
};

mod rewrite;
use rewrite::{
    check_limits, check_options_limits, emit_rewrite, measure_output, snapshot_matches_write,
};

const IMAGE_ADJUSTMENTS_FIELD: u32 = 14;
const EXPOSURE_FIELD: u32 = 1;
const SATURATION_FIELD: u32 = 2;
const ENHANCE_FIELD: u32 = 13;
const MAX_RECURSION: u32 = 64;

/// Finite limits for one complete `TSD.ImageArchive` payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Construct a bounded payload policy.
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
        }
    }

    /// Construct a conservative policy from one source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(bytes, bytes.saturating_mul(4), bytes.saturating_mul(8), 8)
    }

    /// Override the source/input ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: usize) -> Self {
        self.max_input_bytes = value;
        self
    }

    /// Override the candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, value: usize) -> Self {
        self.max_output_bytes = value;
        self
    }

    /// Override the field/work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, fields: usize, work_bytes: usize) -> Self {
        self.max_fields = fields;
        self.max_work_bytes = work_bytes;
        self
    }

    /// Override the nesting ceiling.
    #[must_use]
    pub const fn with_recursion_limit(mut self, value: u32) -> Self {
        self.recursion_limit = value;
        self
    }

    /// Return the configured input ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Return the configured output ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Return the configured field ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Return the configured work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            .with_unknown_field_limit(self.max_input_bytes)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Resource axis that rejected a decode or prepared execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source bytes exceeded the input ceiling.
    InputBytes,
    /// Candidate bytes exceeded the output ceiling.
    OutputBytes,
    /// Strict field visits exceeded the field ceiling.
    Fields,
    /// Strict work exceeded the work ceiling.
    Work,
    /// Protobuf nesting exceeded the nesting ceiling.
    Nesting,
    /// Candidate allocation count exceeded its ceiling.
    Allocations,
    /// Candidate scratch exceeded its ceiling.
    Scratch,
    /// Candidate retained bytes exceeded its ceiling.
    Retained,
}

/// Strict codec failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(&'static str),
    Duplicate(&'static str),
    WrongWire(&'static str),
    NonCanonical(&'static str),
    Invalid(&'static str),
    Limit {
        axis: DecodeLimit,
        observed: usize,
        maximum: usize,
    },
    Nesting {
        observed: u32,
        maximum: u32,
    },
    Allocation(usize),
    Projection,
}

impl DecodeError {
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

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn invalid(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Invalid(reason),
        }
    }

    const fn wire(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(reason),
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation(amount),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    const fn limit(axis: DecodeLimit, observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Limit {
                axis,
                observed,
                maximum,
            },
        }
    }

    const fn nesting(observed: u32, maximum: u32) -> Self {
        Self {
            kind: DecodeErrorKind::Nesting { observed, maximum },
        }
    }

    /// Return the rejected resource axis, if any.
    #[must_use]
    pub const fn limit_kind(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit { axis, .. } => Some(axis),
            DecodeErrorKind::Nesting { .. } => Some(DecodeLimit::Nesting),
            _ => None,
        }
    }

    /// Return exact observed/maximum values for a resource failure.
    #[must_use]
    pub const fn limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit {
                observed, maximum, ..
            } => Some((observed, maximum)),
            DecodeErrorKind::Nesting { observed, maximum } => {
                Some((observed as usize, maximum as usize))
            },
            _ => None,
        }
    }

    /// Return the structured resource observation used by format adapters.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<(DecodeLimit, usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit {
                axis,
                observed,
                maximum,
            } => Some((axis, observed, maximum)),
            DecodeErrorKind::Nesting { observed, maximum } => {
                Some((DecodeLimit::Nesting, observed as usize, maximum as usize))
            },
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            DecodeErrorKind::Wire(reason) => write!(formatter, "invalid protobuf wire: {reason}"),
            DecodeErrorKind::Duplicate(field) => write!(formatter, "duplicate known field {field}"),
            DecodeErrorKind::WrongWire(field) => write!(formatter, "wrong wire type for {field}"),
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf: {reason}")
            },
            DecodeErrorKind::Invalid(reason) => formatter.write_str(reason),
            DecodeErrorKind::Limit {
                axis,
                observed,
                maximum,
            } => write!(
                formatter,
                "image adjustments {axis:?} limit exceeded: {observed} > {maximum}"
            ),
            DecodeErrorKind::Nesting { observed, maximum } => write!(
                formatter,
                "image adjustments Nesting limit exceeded: {observed} > {maximum}"
            ),
            DecodeErrorKind::Allocation(bytes) => write!(
                formatter,
                "image adjustments output allocation failed for {bytes} bytes"
            ),
            DecodeErrorKind::Projection => formatter
                .write_str("Buffa image-adjustments projection disagrees with strict source scan"),
        }
    }
}

impl std::error::Error for DecodeError {}

/// Borrowed semantic facts from one complete `TSD.ImageArchive` payload.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ImageAdjustmentsSnapshot<'source> {
    exposure: Option<f32>,
    saturation: Option<f32>,
    enhance: Option<bool>,
    has_image_adjustments: bool,
    raw: &'source [u8],
}

impl<'source> ImageAdjustmentsSnapshot<'source> {
    /// Return optional native exposure, preserving proto2 presence.
    #[must_use]
    pub const fn exposure(self) -> Option<f32> {
        self.exposure
    }

    /// Return optional native saturation, preserving proto2 presence.
    #[must_use]
    pub const fn saturation(self) -> Option<f32> {
        self.saturation
    }

    /// Return optional native automatic-enhancement value.
    #[must_use]
    pub const fn enhance(self) -> Option<bool> {
        self.enhance
    }

    /// Alias for [`Self::enhance`].
    #[must_use]
    pub const fn enhancement(self) -> Option<bool> {
        self.enhance
    }

    /// Return the effective enhancement value, treating absence as false.
    #[must_use]
    pub const fn is_enhanced(self) -> bool {
        matches!(self.enhance, Some(true))
    }

    /// Return whether outer field 14 was present, including an empty message.
    #[must_use]
    pub const fn has_image_adjustments(self) -> bool {
        self.has_image_adjustments
    }

    /// Return the exact caller-owned bytes that were validated.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Requested semantic values for an image-adjustments rewrite.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ImageAdjustmentsWrite {
    exposure: Option<f32>,
    saturation: Option<f32>,
    enhance: Option<bool>,
}

impl Default for ImageAdjustmentsWrite {
    fn default() -> Self {
        Self::new()
    }
}

impl ImageAdjustmentsWrite {
    /// Construct a request that clears all selected fields.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            exposure: None,
            saturation: None,
            enhance: None,
        }
    }

    /// Construct all selected values directly.
    #[must_use]
    pub const fn from_values(
        exposure: Option<f32>,
        saturation: Option<f32>,
        enhance: Option<bool>,
    ) -> Self {
        Self {
            exposure,
            saturation,
            enhance,
        }
    }

    /// Replace the requested exposure.
    #[must_use]
    pub const fn with_exposure(mut self, value: Option<f32>) -> Self {
        self.exposure = value;
        self
    }

    /// Replace the requested saturation.
    #[must_use]
    pub const fn with_saturation(mut self, value: Option<f32>) -> Self {
        self.saturation = value;
        self
    }

    /// Replace the requested enhancement.
    #[must_use]
    pub const fn with_enhance(mut self, value: Option<bool>) -> Self {
        self.enhance = value;
        self
    }

    /// Alias for [`Self::with_enhance`].
    #[must_use]
    pub const fn with_enhancement(self, value: Option<bool>) -> Self {
        self.with_enhance(value)
    }

    /// Return the requested exposure.
    #[must_use]
    pub const fn exposure(self) -> Option<f32> {
        self.exposure
    }

    /// Return the requested saturation.
    #[must_use]
    pub const fn saturation(self) -> Option<f32> {
        self.saturation
    }

    /// Return the requested enhancement.
    #[must_use]
    pub const fn enhance(self) -> Option<bool> {
        self.enhance
    }

    /// Alias for [`Self::enhance`].
    #[must_use]
    pub const fn enhancement(self) -> Option<bool> {
        self.enhance
    }
}

/// Exact source decode accounting.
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

/// Exact rewrite accounting returned by [`RewriteOutput`].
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

/// Prepared output and exact execution requirements.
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
    /// Return exact limits for this prepared operation.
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

/// Limits replayed against a prepared rewrite before output allocation.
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
    /// Build exact limits from prepared requirements.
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

/// Candidate output plus exact rewrite accounting.
#[derive(Debug, Clone, PartialEq)]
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
    pub fn into_bytes(self) -> Vec<u8> {
        self.output
    }
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Borrowed source rewrite prepared for exact execution-limit replay.
#[derive(Debug, Clone, Copy)]
pub struct PreparedImageAdjustmentsRewrite<'source> {
    source: &'source [u8],
    write: ImageAdjustmentsWrite,
    options: DecodeOptions,
    report: DecodeReport,
    requirements: RewriteExecutionRequirements,
    source_fields: usize,
    source_work_bytes: usize,
    source_allocations: usize,
    candidate_fields: usize,
    candidate_work_bytes: usize,
    candidate_allocations: usize,
    candidate_scratch_bytes: usize,
}

impl<'source> PreparedImageAdjustmentsRewrite<'source> {
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.report
    }

    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute only after all physical/resource ceilings pass.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_limits(self.requirements, limits)?;
        check_options_limits(self.requirements, self.options)?;
        let (output, source_scan) = emit_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.options,
        )?;
        if source_scan.fields != self.source_fields
            || source_scan.work_bytes != self.source_work_bytes
            || source_scan.allocations != self.source_allocations
            || source_scan.max_depth > self.requirements.max_depth
        {
            return Err(DecodeError::projection());
        }

        let readback_options = DecodeOptions::new(
            output.len(),
            self.candidate_fields,
            self.candidate_work_bytes,
            self.options.recursion_limit,
        );
        let (snapshot, candidate_scan) = scan_source_parts(&output, readback_options)?;
        if candidate_scan.fields != self.candidate_fields
            || candidate_scan.work_bytes != self.candidate_work_bytes
            || candidate_scan.allocations != self.candidate_allocations
            || candidate_scan.scratch_bytes != self.candidate_scratch_bytes
            || candidate_scan.max_depth > self.requirements.max_depth
        {
            return Err(DecodeError::projection());
        }
        force_buffa(
            &output,
            readback_options.with_max_input_bytes(output.len()),
            snapshot,
        )?;
        if !snapshot_matches_write(snapshot, self.write) {
            return Err(DecodeError::projection());
        }
        let report = RewriteReport {
            input_bytes: self.source.len(),
            output_bytes: output.len(),
            fields: self.requirements.fields,
            work_bytes: self.requirements.work_bytes,
            max_depth: self.requirements.max_depth,
            allocations: self.requirements.allocations,
            retained_bytes: self.requirements.retained_bytes,
            scratch_bytes: self.requirements.scratch_bytes,
            changed: output != self.source,
        };
        Ok(RewriteOutput { output, report })
    }
}

/// Strictly decode image-adjustment controls from one complete ImageArchive.
pub fn decode_image_adjustments(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ImageAdjustmentsSnapshot<'_>, DecodeError> {
    Ok(decode_image_adjustments_with_report(source, options)?.0)
}

/// Strictly decode image adjustments and return exact source accounting.
pub fn decode_image_adjustments_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ImageAdjustmentsSnapshot<'_>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let (snapshot, scan) = scan_source_parts(source, options)?;
    force_buffa(source, options, snapshot)?;
    Ok((
        snapshot,
        DecodeReport {
            input_bytes: source.len(),
            fields: scan.fields,
            work_bytes: scan.work_bytes,
            max_depth: scan.max_depth,
            allocations: scan.allocations,
            retained_bytes: source.len(),
            scratch_bytes: scan.scratch_bytes,
        },
    ))
}

/// Prepare a strict image-adjustments rewrite without allocating output.
pub fn prepare_image_adjustments_rewrite<'source>(
    source: &'source [u8],
    write: ImageAdjustmentsWrite,
    options: DecodeOptions,
) -> Result<PreparedImageAdjustmentsRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    let scan = scan_source_parts_with_storage(source, options)?;
    force_buffa(source, options, scan.snapshot)?;
    validate_write(write)?;
    let measure = measure_output(source, &scan, write)?;
    if measure.bytes > options.max_output_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::OutputBytes,
            measure.bytes,
            options.max_output_bytes,
        ));
    }
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.bytes,
        fields: scan.fields.checked_add(measure.fields).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?,
        work_bytes: scan.work_bytes.checked_add(measure.work).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes)
        })?,
        max_depth: scan.max_depth.max(measure.max_depth),
        allocations: scan
            .allocations
            .checked_add(usize::from(measure.bytes != 0))
            .and_then(|value| value.checked_add(measure.allocations))
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Allocations, usize::MAX, usize::MAX))?,
        retained_bytes: measure.bytes,
        scratch_bytes: scan
            .scratch_bytes
            .checked_add(measure.scratch_bytes)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))?,
    };
    check_options_limits(requirements, options)?;
    Ok(PreparedImageAdjustmentsRewrite {
        source,
        write,
        options,
        report: DecodeReport {
            input_bytes: source.len(),
            fields: scan.fields,
            work_bytes: scan.work_bytes,
            max_depth: scan.max_depth,
            allocations: scan.allocations,
            retained_bytes: source.len(),
            scratch_bytes: scan.scratch_bytes,
        },
        requirements,
        source_fields: scan.fields,
        source_work_bytes: scan.work_bytes,
        source_allocations: scan.allocations,
        candidate_fields: measure.fields,
        candidate_work_bytes: measure.work,
        candidate_allocations: measure.allocations,
        candidate_scratch_bytes: measure.scratch_bytes,
    })
}

/// Rewrite image-adjustment controls with exact prepared limits.
pub fn rewrite_image_adjustments(
    source: &[u8],
    write: ImageAdjustmentsWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_image_adjustments_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_output())
}

fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::InputBytes,
            source.len(),
            options.max_input_bytes,
        ));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::nesting(options.recursion_limit, MAX_RECURSION));
    }
    Ok(())
}

fn validate_write(write: ImageAdjustmentsWrite) -> Result<(), DecodeError> {
    validate_adjustment(write.exposure, "exposure")?;
    validate_adjustment(write.saturation, "saturation")?;
    Ok(())
}

fn validate_adjustment(value: Option<f32>, name: &'static str) -> Result<(), DecodeError> {
    if value.is_some_and(|value| !value.is_finite() || !(-1.0..=1.0).contains(&value)) {
        return Err(DecodeError::invalid(name));
    }
    Ok(())
}

fn force_buffa(
    source: &[u8],
    options: DecodeOptions,
    strict: ImageAdjustmentsSnapshot<'_>,
) -> Result<(), DecodeError> {
    let view: projection::ImageArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::projection())?;
    let projected = view
        .image_adjustments
        .get()
        .map_err(|_| DecodeError::projection())?;
    let Some(projected) = projected else {
        return (!strict.has_image_adjustments)
            .then_some(())
            .ok_or_else(DecodeError::projection);
    };
    if !strict.has_image_adjustments
        || projected.exposure != strict.exposure
        || projected.saturation != strict.saturation
        || projected.enhance != strict.enhance
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

#[cfg(test)]
mod parity_tests;

#[cfg(test)]
mod tests;
