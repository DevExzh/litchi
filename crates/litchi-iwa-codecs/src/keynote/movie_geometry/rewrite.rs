use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, GEOMETRY_EXECUTE_ALLOCATIONS,
    MAX_RECURSION, MovieGeometrySnapshot, MovieGeometryWrite, MoviePositionWrite,
    MovieTransformSnapshot, MovieTransformWrite, POSITION_EXECUTE_ALLOCATIONS, Point,
    TRANSFORM_EXECUTE_ALLOCATIONS, TransformField, check_limits, combine_position_prepare_report,
    decode_movie_geometry_with_report, decode_movie_position_with_report,
    decode_movie_transform_with_report, emit_position_rewrite, emit_rewrite,
    emit_transform_rewrite, force_buffa, measure_output, measure_position_output,
    measure_transform_output, position_rewrite_requirements, residual_options,
    rewrite_requirements, scan_document, scan_document_position, scan_document_projection,
    scan_report,
};

/// Exact prepared execution requirements.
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

    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Execution ceilings replayed before output allocation.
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

/// Candidate bytes and its exact replay report.
#[derive(Debug, Clone, PartialEq)]
pub struct RewriteOutput {
    pub(super) output: Vec<u8>,
    pub(super) report: RewriteReport,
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

/// Exact successful rewrite accounting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    pub(super) changed: bool,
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

/// Prepared source rewrite. Preparation performs strict sizing and no output
/// allocation; execution replays the exact requirements before allocating.
#[derive(Debug, Clone, Copy)]
pub struct PreparedMovieGeometryRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) write: MovieGeometryWrite,
    pub(super) options: DecodeOptions,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) source_report: DecodeReport,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    candidate_depth: u32,
}

impl<'source> PreparedMovieGeometryRewrite<'source> {
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the prepared rewrite with exact residual ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_limits(self.requirements, limits)?;
        let output = emit_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.options,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::plain(
                "geometry rewrite size disagreed with preflight",
            ));
        }
        let candidate_options = DecodeOptions::new(
            output.len(),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth,
        )
        .with_max_output_bytes(self.requirements.output_bytes)
        .with_max_allocations(self.requirements.allocations)
        .with_max_retained_bytes(self.requirements.retained_bytes)
        .with_max_scratch_bytes(self.requirements.scratch_bytes);
        let (snapshot, candidate_report) =
            decode_movie_geometry_with_report(&output, candidate_options)?;
        if candidate_report.fields() != self.candidate_fields
            || candidate_report.work_bytes() != self.candidate_work
            || candidate_report.max_depth() != self.candidate_depth
            || snapshot
                != (MovieGeometrySnapshot {
                    position: self.write.position,
                    size: self.write.size,
                })
        {
            return Err(DecodeError::plain(
                "geometry rewrite candidate disagreed with preflight",
            ));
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
            changed: output.as_slice() != self.source,
        };
        Ok(RewriteOutput { output, report })
    }
}

/// Prepared source rewrite for only the movie position.
///
/// Preparation performs strict source validation and complete output sizing;
/// execution replays the exact requirements before allocating a candidate.
/// The borrowed source remains the atomic failure boundary.
#[derive(Debug, Clone, Copy)]
pub struct PreparedMoviePositionRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) write: MoviePositionWrite,
    pub(super) options: DecodeOptions,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) source_report: DecodeReport,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    candidate_depth: u32,
}

impl<'source> PreparedMoviePositionRewrite<'source> {
    /// Return strict source accounting captured during preparation.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    /// Return the exact residual execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the prepared position rewrite with exact ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_limits(self.requirements, limits)?;
        let output = emit_position_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.options,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::plain(
                "movie position rewrite size disagreed with preflight",
            ));
        }
        let candidate_options = DecodeOptions::new(
            output.len(),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth,
        )
        .with_max_output_bytes(self.requirements.output_bytes)
        .with_max_allocations(self.requirements.allocations)
        .with_max_retained_bytes(self.requirements.retained_bytes)
        .with_max_scratch_bytes(self.requirements.scratch_bytes);
        let (position, candidate_report) =
            decode_movie_position_with_report(&output, candidate_options)?;
        if candidate_report.fields() != self.candidate_fields
            || candidate_report.work_bytes() != self.candidate_work
            || candidate_report.max_depth() != self.candidate_depth
            || position != self.write.position
        {
            return Err(DecodeError::plain(
                "movie position rewrite candidate disagreed with preflight",
            ));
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
            changed: output.as_slice() != self.source,
        };
        Ok(RewriteOutput { output, report })
    }
}

/// Prepared optional transform rewrite.  Preparation performs strict source
/// validation and output sizing; execution is the single candidate-producing
/// step.
#[derive(Debug, Clone, Copy)]
pub struct PreparedMovieTransformRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) write: MovieTransformWrite,
    pub(super) options: DecodeOptions,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) source_report: DecodeReport,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    candidate_depth: u32,
    candidate_transform: MovieTransformSnapshot,
}

impl<'source> PreparedMovieTransformRewrite<'source> {
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the prepared optional transform rewrite with exact ceilings.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_limits(self.requirements, limits)?;
        let output = emit_transform_rewrite(
            self.source,
            self.write,
            self.requirements.output_bytes,
            self.options,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::plain(
                "movie transform rewrite size disagreed with preflight",
            ));
        }
        let candidate_options = DecodeOptions::new(
            output.len(),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth,
        )
        .with_max_output_bytes(self.requirements.output_bytes)
        .with_max_allocations(self.requirements.allocations)
        .with_max_retained_bytes(self.requirements.retained_bytes)
        .with_max_scratch_bytes(self.requirements.scratch_bytes);
        let (transform, candidate_report) =
            decode_movie_transform_with_report(&output, candidate_options)?;
        if candidate_report.fields() != self.candidate_fields
            || candidate_report.work_bytes() != self.candidate_work
            || candidate_report.max_depth() != self.candidate_depth
            || transform != self.candidate_transform
        {
            return Err(DecodeError::plain(
                "movie transform rewrite candidate disagreed with preflight",
            ));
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
            changed: output.as_slice() != self.source,
        };
        Ok(RewriteOutput { output, report })
    }
}

/// Prepare a position/size rewrite without allocating candidate output.
pub fn prepare_movie_geometry_rewrite<'source>(
    source: &'source [u8],
    write: MovieGeometryWrite,
    options: DecodeOptions,
) -> Result<PreparedMovieGeometryRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    validate_write(write)?;
    let (_snapshot, source_scan) = scan_document(source, options)?;
    let source_fields = source_scan.fields;
    force_buffa(source, options)?;
    let output_measure = measure_output(source, write, source_fields, source_scan, options)?;
    if output_measure.bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::Output {
            observed: output_measure.bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let requirements = rewrite_requirements(
        source.len(),
        source_scan,
        output_measure,
        options,
        GEOMETRY_EXECUTE_ALLOCATIONS,
    )?;
    Ok(PreparedMovieGeometryRewrite {
        source,
        write,
        options,
        requirements,
        source_report: scan_report(source, source_scan, options)?,
        candidate_fields: output_measure.fields,
        candidate_work: output_measure.work,
        candidate_depth: output_measure.max_depth,
    })
}

/// Rewrite position and size while preserving every other source span.
pub fn rewrite_movie_geometry(
    source: &[u8],
    write: MovieGeometryWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_movie_geometry_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_output())
}

/// Prepare a rewrite of only `MovieArchive.super.geometry.position`.
pub fn prepare_movie_position_rewrite<'source>(
    source: &'source [u8],
    write: MoviePositionWrite,
    options: DecodeOptions,
) -> Result<PreparedMoviePositionRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    validate_position_write(write)?;
    let (_position, source_scan) = scan_document_position(source, options)?;
    let source_report = scan_report(source, source_scan, options)?;
    force_buffa(source, options)?;
    let measurement_options = residual_options(options, source_report)?;
    let output_measure =
        measure_position_output(source, source_scan, measurement_options, options)?;
    if output_measure.bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::Output {
            observed: output_measure.bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let requirements = position_rewrite_requirements(
        source.len(),
        source_scan,
        output_measure,
        options,
        POSITION_EXECUTE_ALLOCATIONS,
    )?;
    Ok(PreparedMoviePositionRewrite {
        source,
        write,
        options,
        requirements,
        source_report: combine_position_prepare_report(source_report, output_measure, options)?,
        candidate_fields: output_measure.fields,
        candidate_work: output_measure.work,
        candidate_depth: output_measure.max_depth,
    })
}

/// Rewrite only the movie position while preserving every other source span.
pub fn rewrite_movie_position(
    source: &[u8],
    write: MoviePositionWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_movie_position_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_output())
}

/// Prepare an optional transform rewrite without allocating candidate output.
pub fn prepare_movie_transform_rewrite<'source>(
    source: &'source [u8],
    write: MovieTransformWrite,
    options: DecodeOptions,
) -> Result<PreparedMovieTransformRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    validate_transform_write(write)?;
    let (_geometry, transform, source_scan) = scan_document_projection(source, options)?;
    force_buffa(source, options)?;
    let output_measure = measure_transform_output(source, write, source_scan, options)?;
    if output_measure.bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::Output {
            observed: output_measure.bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let requirements = rewrite_requirements(
        source.len(),
        source_scan,
        output_measure,
        options,
        TRANSFORM_EXECUTE_ALLOCATIONS,
    )?;
    Ok(PreparedMovieTransformRewrite {
        source,
        write,
        options,
        requirements,
        source_report: scan_report(source, source_scan, options)?,
        candidate_fields: output_measure.fields,
        candidate_work: output_measure.work,
        candidate_depth: output_measure.max_depth,
        candidate_transform: transform_after_write(transform, write),
    })
}

/// Rewrite optional transform fields while preserving every other source span.
pub fn rewrite_movie_transform(
    source: &[u8],
    write: MovieTransformWrite,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_movie_transform_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_output())
}

fn transform_after_write(
    current: MovieTransformSnapshot,
    write: MovieTransformWrite,
) -> MovieTransformSnapshot {
    MovieTransformSnapshot {
        flags: match write.flags {
            TransformField::Preserve => current.flags,
            TransformField::Set(value) => Some(value),
            TransformField::Clear => None,
        },
        angle_degrees: match write.angle_degrees {
            TransformField::Preserve => current.angle_degrees,
            TransformField::Set(value) => Some(value),
            TransformField::Clear => None,
        },
    }
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

fn validate_write(write: MovieGeometryWrite) -> Result<(), DecodeError> {
    validate_position(write.position)?;
    if !write.size.width.is_finite()
        || !write.size.height.is_finite()
        || write.size.width <= 0.0
        || write.size.height <= 0.0
    {
        return Err(DecodeError::plain(
            "movie geometry size must be finite and positive",
        ));
    }
    Ok(())
}

fn validate_position_write(write: MoviePositionWrite) -> Result<(), DecodeError> {
    validate_position(write.position)
}

fn validate_position(position: Point) -> Result<(), DecodeError> {
    if !position.x.is_finite() || !position.y.is_finite() {
        return Err(DecodeError::plain("movie geometry position must be finite"));
    }
    Ok(())
}

fn validate_transform_write(write: MovieTransformWrite) -> Result<(), DecodeError> {
    if let TransformField::Set(value) = write.angle_degrees {
        if !value.is_finite() {
            return Err(DecodeError::plain("movie transform angle must be finite"));
        }
    }
    Ok(())
}
