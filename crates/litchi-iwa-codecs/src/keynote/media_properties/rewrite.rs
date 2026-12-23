use super::{
    BUFFA_LOGICAL_ALLOCATIONS, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    EXECUTE_ALLOCATIONS, MoviePropertiesSnapshot, MoviePropertiesWrite, PropertyUpdate,
    check_combined_requirements, check_execution_limits, check_requirements,
    combine_prepare_report, decode_movie_properties_with_report, emit_rewrite, finish_report,
    measure_rewrite, residual_options, scan_source, validate_candidate_output_size, validate_input,
};

/// Exact prepared execution requirements.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate strict scan visits.
    pub fields: usize,
    /// Aggregate work bytes.
    pub work_bytes: usize,
    /// Maximum nesting depth.
    pub max_depth: u32,
    /// Logical allocations.
    pub allocations: usize,
    /// Source and candidate retained bytes.
    pub retained_bytes: usize,
    /// Parser/output scratch bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Convert requirements into matching execution ceilings.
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

    /// Alias used by package adapters.
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-supplied ceilings replayed before candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    /// Candidate output ceiling.
    pub output_bytes: usize,
    /// Field-visit ceiling.
    pub fields: usize,
    /// Work-byte ceiling.
    pub work_bytes: usize,
    /// Nesting ceiling.
    pub max_depth: u32,
    /// Allocation ceiling.
    pub allocations: usize,
    /// Retained-byte ceiling.
    pub retained_bytes: usize,
    /// Scratch-byte ceiling.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact ceilings from one prepared requirement set.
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

/// Exact result accounting for one rewrite.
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

/// Owned candidate output and exact accounting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) output: Vec<u8>,
    pub(super) report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow the rewritten bytes.
    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.output
    }

    /// Consume the result and return rewritten bytes.
    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.output
    }

    /// Alias returning the owned candidate bytes.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.output
    }

    /// Borrow the candidate bytes under the common codec naming convention.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.output
    }

    /// Return exact rewrite accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// A source-bound rewrite prepared without allocating candidate output.
#[derive(Debug, Clone, Copy)]
pub struct PreparedMoviePropertiesRewrite<'source, 'value> {
    pub(super) source: &'source [u8],
    pub(super) update: NormalizedWrite<'value>,
    pub(super) options: DecodeOptions,
    pub(super) source_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    candidate_depth: u32,
}

impl PreparedMoviePropertiesRewrite<'_, '_> {
    /// Return source and preparation accounting.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    /// Return exact requirements for candidate execution.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Allocate, emit, and candidate-readback the source-preserving rewrite.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError::allocation(self.requirements.output_bytes))?;
        emit_rewrite(
            self.source,
            self.update,
            self.requirements.output_bytes,
            self.options,
            &mut output,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }

        let mut changed = false;
        for (left, right) in self.source.iter().zip(&output) {
            if left != right {
                changed = true;
                break;
            }
        }
        changed |= self.source.len() != output.len();

        let candidate_options = DecodeOptions {
            max_message_bytes: output.len().max(1),
            max_output_bytes: self.options.max_output_bytes.max(output.len()),
            max_fields: self.candidate_fields,
            max_work_bytes: self.candidate_work,
            max_allocations: self.requirements.allocations,
            max_retained_bytes: self.requirements.retained_bytes,
            max_scratch_bytes: self.requirements.scratch_bytes,
            ..self.options
        };
        let (candidate, report) = decode_movie_properties_with_report(&output, candidate_options)?;
        if report.fields != self.candidate_fields
            || report.work_bytes != self.candidate_work
            || report.max_depth != self.candidate_depth
            || !matches_update(candidate, self.update)
        {
            return Err(DecodeError::projection());
        }

        Ok(RewriteOutput {
            output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.requirements.output_bytes,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
                changed,
            },
        })
    }
}

/// Prepare a source-preserving rewrite without allocating candidate output.
pub fn prepare_movie_properties_rewrite<'source, 'value>(
    source: &'source [u8],
    write: MoviePropertiesWrite<'value>,
    options: DecodeOptions,
) -> Result<PreparedMoviePropertiesRewrite<'source, 'value>, DecodeError> {
    validate_input(source, options)?;
    let scan = scan_source(source, options)?;
    let source_report = finish_report(source, scan.accounting, scan.max_depth, options)?;
    let normalized = normalize_write(scan.snapshot, write);
    let measurement_options = residual_options(options, source_report)?;
    let measure = measure_rewrite(
        source,
        &scan.drawable,
        scan.super_field,
        normalized,
        scan.accounting,
        scan.max_depth,
        measurement_options,
    )?;
    let prepare_report = combine_prepare_report(source_report, measure, options)?;
    let staging_scratch = measure.output_bytes.checked_mul(2).ok_or_else(|| {
        DecodeError::limit(DecodeLimit::Scratch {
            observed: usize::MAX,
            maximum: options.max_scratch_bytes,
        })
    })?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: measure.output_bytes,
        fields: scan
            .accounting
            .fields
            .checked_add(measure.candidate_fields)
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields,
                })
            })?,
        work_bytes: scan
            .accounting
            .work_bytes
            .checked_add(measure.candidate_work)
            .and_then(|value| value.checked_add(measure.output_bytes))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes,
                })
            })?,
        max_depth: scan.max_depth,
        allocations: scan
            .accounting
            .allocations
            .checked_mul(2)
            .and_then(|value| value.checked_add(BUFFA_LOGICAL_ALLOCATIONS))
            .and_then(|value| value.checked_add(EXECUTE_ALLOCATIONS))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Allocations {
                    observed: usize::MAX,
                    maximum: options.max_allocations,
                })
            })?,
        retained_bytes: source
            .len()
            .checked_add(measure.output_bytes)
            .and_then(|value| value.checked_add(measure.new_drawable_bytes))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Retained {
                    observed: usize::MAX,
                    maximum: options.max_retained_bytes,
                })
            })?,
        scratch_bytes: scan
            .accounting
            .scratch_bytes
            .checked_add(staging_scratch)
            .and_then(|value| value.checked_add(measure.output_scratch))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Scratch {
                    observed: usize::MAX,
                    maximum: options.max_scratch_bytes,
                })
            })?,
    };
    validate_candidate_output_size(requirements.output_bytes, options)?;
    check_requirements(requirements, options)?;
    check_combined_requirements(prepare_report, requirements, options)?;
    Ok(PreparedMoviePropertiesRewrite {
        source,
        update: normalized,
        options,
        source_report: prepare_report,
        requirements,
        candidate_fields: measure.candidate_fields,
        candidate_work: measure.candidate_work,
        candidate_depth: scan.max_depth.max(measure.measurement_depth),
    })
}

/// Rewrite selected MovieArchive drawable properties.
pub fn rewrite_movie_properties(
    source: &[u8],
    write: MoviePropertiesWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_movie_properties_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_output())
}

/// Rewrite selected properties and return exact accounting.
pub fn rewrite_movie_properties_with_report(
    source: &[u8],
    write: MoviePropertiesWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_movie_properties_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report;
    Ok((output.into_output(), report))
}

#[derive(Debug, Clone, Copy)]
pub(super) struct NormalizedWrite<'value> {
    pub(super) hyperlink: PropertyUpdate<&'value str>,
    pub(super) locked: PropertyUpdate<bool>,
    pub(super) aspect_ratio_locked: PropertyUpdate<bool>,
    pub(super) accessibility_description: PropertyUpdate<&'value str>,
}

fn normalize_write<'value>(
    current: MoviePropertiesSnapshot<'_>,
    write: MoviePropertiesWrite<'value>,
) -> NormalizedWrite<'value> {
    NormalizedWrite {
        hyperlink: normalize_string(current.hyperlink, write.hyperlink),
        locked: normalize_bool(current.locked, write.locked),
        aspect_ratio_locked: normalize_bool(current.aspect_ratio_locked, write.aspect_ratio_locked),
        accessibility_description: normalize_string(
            current.accessibility_description,
            write.accessibility_description,
        ),
    }
}

fn normalize_string<'value>(
    current: Option<&str>,
    update: PropertyUpdate<&'value str>,
) -> PropertyUpdate<&'value str> {
    match update {
        PropertyUpdate::Set(value) if current == Some(value) => PropertyUpdate::Preserve,
        PropertyUpdate::Clear if current.is_none() => PropertyUpdate::Preserve,
        other => other,
    }
}

fn normalize_bool(current: Option<bool>, update: PropertyUpdate<bool>) -> PropertyUpdate<bool> {
    match update {
        PropertyUpdate::Set(value) if current == Some(value) => PropertyUpdate::Preserve,
        PropertyUpdate::Clear if current.is_none() => PropertyUpdate::Preserve,
        other => other,
    }
}

fn matches_update(current: MoviePropertiesSnapshot<'_>, update: NormalizedWrite<'_>) -> bool {
    matches_string(current.hyperlink, update.hyperlink)
        && matches_bool(current.locked, update.locked)
        && matches_bool(current.aspect_ratio_locked, update.aspect_ratio_locked)
        && matches_string(
            current.accessibility_description,
            update.accessibility_description,
        )
}

fn matches_string(current: Option<&str>, update: PropertyUpdate<&str>) -> bool {
    match update {
        PropertyUpdate::Preserve => true,
        PropertyUpdate::Set(value) => current == Some(value),
        PropertyUpdate::Clear => current.is_none(),
    }
}

fn matches_bool(current: Option<bool>, update: PropertyUpdate<bool>) -> bool {
    match update {
        PropertyUpdate::Preserve => true,
        PropertyUpdate::Set(value) => current == Some(value),
        PropertyUpdate::Clear => current.is_none(),
    }
}
