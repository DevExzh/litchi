//! Strict, generated-free projection and source-preserving rewrite for the
//! scalar playback settings of `TSD.MovieArchive`.
//!
//! The complete movie graph is deliberately outside this module.  The raw
//! payload remains the preservation authority; the private Buffa sidecar is
//! used only as a bounded lazy ingress cross-check after the strict scanner.

use std::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;
use litchi_iwa_protos::buffa_movie_playback_generated::LitchiIwaProjection as projection;

mod scan;
use scan::{
    Budget, OutputMeasure, ParseAccounting, ParsedField, parse_root, parsed_fields_scratch,
    scan_source_parts, scan_source_with_accounting, varint_len,
};

mod rewrite;
use rewrite::{check_limits, emit_rewrite, measure_output, snapshot_matches_write};

const SUPER_FIELD: u32 = 1;
const START_FIELD: u32 = 3;
const END_FIELD: u32 = 4;
const POSTER_FIELD: u32 = 5;
const LEGACY_LOOP_FIELD: u32 = 6;
const VOLUME_FIELD: u32 = 7;
const MODERN_LOOP_FIELD: u32 = 24;
const MAX_RECURSION: u32 = 64;

/// Finite limits for one source payload.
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
    Missing(&'static str),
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
    const fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Missing(field),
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

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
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

    /// Return exact observed/maximum values for a byte/field/work failure.
    #[must_use]
    pub const fn limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit {
                observed, maximum, ..
            } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return the structured resource observation used by package adapters.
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
            DecodeErrorKind::Missing(field) => write!(formatter, "missing required field {field}"),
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
            } => {
                write!(
                    formatter,
                    "movie playback {axis:?} limit exceeded: {observed} > {maximum}"
                )
            },
            DecodeErrorKind::Nesting { observed, maximum } => {
                write!(
                    formatter,
                    "movie playback Nesting limit exceeded: {observed} > {maximum}"
                )
            },
            DecodeErrorKind::Allocation(bytes) => {
                write!(
                    formatter,
                    "movie playback output allocation failed for {bytes} bytes"
                )
            },
            DecodeErrorKind::Projection => {
                formatter.write_str("Buffa playback projection disagrees with strict source scan")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

/// Borrowed semantic playback facts. Values are native finite seconds and
/// raw loop discriminants; package crates convert them to archive-free types.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MoviePlaybackSnapshot {
    /// Whether the required movie drawable envelope was present.
    pub has_super: bool,
    /// Optional native start time in seconds.
    pub start_time: Option<f32>,
    /// Required native end time in seconds.
    pub end_time: f32,
    /// Optional native poster time in seconds.
    pub poster_time: Option<f32>,
    /// Effective loop discriminant, preserving unknown future values.
    pub loop_mode: Option<i32>,
    /// Optional native volume multiplier.
    pub volume: Option<f32>,
    /// Whether legacy loop field 6 was present.
    pub has_legacy_loop: bool,
    /// Whether modern loop field 24 was present.
    pub has_modern_loop: bool,
}

impl MoviePlaybackSnapshot {
    /// Return the effective loop discriminant.
    #[must_use]
    pub const fn loop_mode(self) -> Option<i32> {
        self.loop_mode
    }
}

/// Requested playback scalar replacement. Optional values clear their native
/// fields when the source contains those fields, while required end time is
/// always emitted.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MoviePlaybackWrite {
    /// Optional native start time in seconds.
    pub start_time: Option<f32>,
    /// Required native end time in seconds.
    pub end_time: f32,
    /// Optional native poster time in seconds.
    pub poster_time: Option<f32>,
    /// Optional raw loop discriminant.
    pub loop_mode: Option<i32>,
    /// Optional native volume multiplier.
    pub volume: Option<f32>,
}

impl MoviePlaybackWrite {
    /// Construct a write with an explicit end time and omitted optionals.
    #[must_use]
    pub const fn new(end_time: f32) -> Self {
        Self {
            start_time: None,
            end_time,
            poster_time: None,
            loop_mode: None,
            volume: None,
        }
    }

    /// Construct all native values directly.
    #[must_use]
    pub const fn from_values(
        start_time: Option<f32>,
        end_time: f32,
        poster_time: Option<f32>,
        loop_mode: Option<i32>,
        volume: Option<f32>,
    ) -> Self {
        Self {
            start_time,
            end_time,
            poster_time,
            loop_mode,
            volume,
        }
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

/// Prepared output and accounting requirements. Preparation performs strict
/// validation and sizing but never allocates the candidate output buffer.
///
/// Execution uses three logical allocations: the source field staging vector,
/// the candidate output buffer, and the candidate field staging vector. The
/// Buffa lazy view is borrowed and contributes no heap allocation. Scratch is
/// the exact reserved capacity of the two field vectors; the output buffer is
/// accounted separately as retained/output bytes.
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
    /// Return a matching exact execution policy.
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

    /// Alias used by package transaction owners.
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
pub struct PreparedMoviePlaybackRewrite<'source> {
    source: &'source [u8],
    write: MoviePlaybackWrite,
    options: DecodeOptions,
    report: DecodeReport,
    requirements: RewriteExecutionRequirements,
    source_fields: usize,
    source_work_bytes: usize,
    candidate_fields: usize,
    candidate_work_bytes: usize,
}

impl<'source> PreparedMoviePlaybackRewrite<'source> {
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
        let (output, source_scan) = emit_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.options,
        )?;
        if source_scan.fields != self.source_fields
            || source_scan.work_bytes != self.source_work_bytes
            || source_scan.max_depth != self.requirements.max_depth
        {
            return Err(DecodeError::projection());
        }
        let readback_options = DecodeOptions::new(
            output.len(),
            self.candidate_fields,
            self.candidate_work_bytes,
            self.requirements.max_depth,
        );
        let (readback, candidate_scan) = scan_source_with_accounting(&output, readback_options)?;
        if candidate_scan.fields != self.candidate_fields
            || candidate_scan.work_bytes != self.candidate_work_bytes
            || candidate_scan.max_depth != self.requirements.max_depth
        {
            return Err(DecodeError::projection());
        }
        force_buffa(
            &output,
            readback_options.with_recursion_limit(self.options.recursion_limit),
        )?;
        if !snapshot_matches_write(readback, self.write) {
            return Err(DecodeError::projection());
        }
        if candidate_scan.scratch_bytes
            != self
                .requirements
                .scratch_bytes
                .saturating_sub(source_scan.scratch_bytes)
        {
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

/// Strictly decode playback settings and exact accounting.
pub fn decode_movie_playback(
    source: &[u8],
    options: DecodeOptions,
) -> Result<MoviePlaybackSnapshot, DecodeError> {
    Ok(decode_movie_playback_with_report(source, options)?.0)
}

/// Strictly decode playback settings and return exact source accounting.
pub fn decode_movie_playback_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(MoviePlaybackSnapshot, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let (snapshot, _fields, accounting) = scan_source_parts(source, options)?;
    force_buffa(source, options)?;
    let report = DecodeReport {
        input_bytes: source.len(),
        fields: accounting.fields,
        work_bytes: accounting.work_bytes,
        max_depth: accounting.max_depth,
        allocations: accounting.allocations,
        retained_bytes: source.len(),
        scratch_bytes: accounting.scratch_bytes,
    };
    Ok((snapshot, report))
}

/// Prepare a strict playback rewrite without allocating candidate output.
pub fn prepare_movie_playback_rewrite<'source>(
    source: &'source [u8],
    write: MoviePlaybackWrite,
    options: DecodeOptions,
) -> Result<PreparedMoviePlaybackRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    let (_snapshot, source_fields, source_scan) = scan_source_parts(source, options)?;
    force_buffa(source, options)?;
    validate_write(write)?;
    let output_measure = measure_output(source, &source_fields, source_scan, write)?;
    if output_measure.bytes > options.max_output_bytes {
        return Err(DecodeError::limit(
            DecodeLimit::OutputBytes,
            output_measure.bytes,
            options.max_output_bytes,
        ));
    }
    let requirements = RewriteExecutionRequirements {
        output_bytes: output_measure.bytes,
        fields: source_scan
            .fields
            .checked_add(output_measure.fields)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Fields, usize::MAX, options.max_fields)
            })?,
        work_bytes: source_scan
            .work_bytes
            .checked_add(output_measure.work)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes)
            })?,
        max_depth: source_scan.max_depth,
        allocations: 3,
        retained_bytes: output_measure.bytes,
        scratch_bytes: source_scan
            .scratch_bytes
            .checked_add(output_measure.scratch_bytes)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))?,
    };
    Ok(PreparedMoviePlaybackRewrite {
        source,
        write,
        options,
        report: DecodeReport {
            input_bytes: source.len(),
            fields: source_scan.fields,
            work_bytes: source_scan.work_bytes,
            max_depth: source_scan.max_depth,
            allocations: source_scan.allocations,
            retained_bytes: source.len(),
            scratch_bytes: source_scan.scratch_bytes,
        },
        requirements,
        source_fields: source_scan.fields,
        source_work_bytes: source_scan.work_bytes,
        candidate_fields: output_measure.fields,
        candidate_work_bytes: output_measure.work,
    })
}

/// Rewrite playback settings with exact prepared limits.
pub fn rewrite_movie_playback(
    source: &[u8],
    write: MoviePlaybackWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_movie_playback_rewrite(source, write, options)?;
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

fn validate_write(write: MoviePlaybackWrite) -> Result<(), DecodeError> {
    validate_time(write.start_time, "startTime")?;
    validate_time(Some(write.end_time), "endTime")?;
    validate_time(write.poster_time, "posterTime")?;
    if let Some(start) = write.start_time {
        if write.end_time <= start {
            return Err(DecodeError::invalid(
                "movie endTime must be later than startTime",
            ));
        }
    }
    if let Some(volume) = write.volume {
        if !volume.is_finite() || !(0.0..=1.0).contains(&volume) {
            return Err(DecodeError::invalid(
                "movie volume must be finite and in 0.0..=1.0",
            ));
        }
    }
    Ok(())
}

fn validate_time(value: Option<f32>, name: &'static str) -> Result<(), DecodeError> {
    if value.is_some_and(|x| !x.is_finite() || x < 0.0) {
        return Err(DecodeError::invalid(name));
    }
    Ok(())
}

fn force_buffa(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let view: projection::MoviePlaybackArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::projection())?;
    // Access every selected lazy scalar so Buffa validates the full sidecar
    // projection, while the strict scanner remains the semantic authority.
    let _ = (
        view.super_,
        view.start_time,
        view.end_time,
        view.poster_time,
        view.loop_option_as_integer,
        view.volume,
        view.loop_option,
    );
    Ok(())
}

#[cfg(test)]
mod tests;
