use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, EXTENSION_FIELDS, FieldPatch,
    Preflight, ThemeArchiveWrite, ThemeExtension, ThemeReferenceSnapshot,
    account_candidate_matches_write, account_candidate_readback, account_emission,
    account_matches_write, decode_theme_archive_internal, emit_wrapper,
    encoded_reference_field_len, ensure_requirements, extension_patch_index,
    extension_reference_field, measure_rewrite, retained_overflow, str, validate_reference,
    validate_theme_extension,
};

/// Exact finite requirements for one prepared theme rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate field visits across preflight, emission, and readback.
    pub fields: usize,
    /// Aggregate strict-plus-Buffa work bytes.
    pub work_bytes: usize,
    /// Maximum nesting depth needed by the transaction.
    pub max_depth: u32,
    /// Logical output allocations.
    pub allocations: usize,
    /// Source and candidate bytes retained together.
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
}

/// Caller-provided ceilings checked before candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    /// Candidate output bytes.
    pub output_bytes: usize,
    /// Aggregate field visits.
    pub fields: usize,
    /// Aggregate work bytes.
    pub work_bytes: usize,
    /// Maximum nesting depth.
    pub max_depth: u32,
    /// Logical output allocations.
    pub allocations: usize,
    /// Source and candidate bytes retained together.
    pub retained_bytes: usize,
    /// Candidate staging bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from prepared requirements.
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

/// Exact accounting for one successful rewrite.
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
    /// Source bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate bytes produced.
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

    /// Maximum nested depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical output allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source and candidate bytes retained together.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Candidate staging bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether a selected source span changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Candidate bytes plus exact rewrite accounting.
#[derive(Debug, PartialEq, Eq)]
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

    /// Consume the output and return candidate bytes.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    /// Return exact rewrite accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Prepared source-preserving rewrite. Execution checks caller limits before
/// allocating the candidate buffer.
#[derive(Debug)]
pub struct PreparedThemeArchiveRewrite<'source, 'write> {
    source: &'source [u8],
    write: ThemeArchiveWrite<'write>,
    preflight: Preflight<'source>,
    requirements: RewriteExecutionRequirements,
    changed: bool,
}

impl<'source, 'write> PreparedThemeArchiveRewrite<'source, 'write> {
    /// Return exact requirements computed before output allocation.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute the prepared rewrite under caller-provided finite limits.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        ensure_requirements(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError::allocation(self.requirements.output_bytes))?;
        emit_wrapper(self.source, self.preflight, self.write, &mut output)?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid(
                "theme rewrite size precharge disagreed with emission",
            ));
        }

        // Candidate readback is part of the same transaction.  Reusing the
        // automatic profile here would silently give the verification pass a
        // fresh field/work allowance unrelated to the requirements admitted
        // above.  Keep the exact aggregate ceilings for every pass.
        let readback_options = DecodeOptions::new(
            output.len().max(1),
            self.requirements.fields,
            self.requirements.work_bytes,
            self.requirements.max_depth.max(1),
        )
        .with_max_output_bytes(self.requirements.output_bytes)
        .with_max_allocations(self.requirements.allocations)
        .with_max_retained_bytes(self.requirements.retained_bytes)
        .with_max_scratch_bytes(self.requirements.scratch_bytes);
        let readback = decode_theme_archive_internal(&output, readback_options)?;
        let mut readback_budget = Budget::from_report(readback_options, readback.report);
        if !account_matches_write(readback.snapshot, self.write, &mut readback_budget)? {
            return Err(DecodeError::projection());
        }

        Ok(RewriteOutput {
            bytes: output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.requirements.output_bytes,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
                changed: self.changed,
            },
        })
    }
}

/// Prepare a complete source-preserving theme rewrite.
pub fn prepare_theme_archive_rewrite<'source, 'write>(
    source: &'source [u8],
    write: ThemeArchiveWrite<'write>,
    options: DecodeOptions,
) -> Result<PreparedThemeArchiveRewrite<'source, 'write>, DecodeError> {
    prepare_theme_archive_rewrite_with_prior_report(source, write, options, None)
}

/// Prepare a complete rewrite after a bounded source read that belongs to the
/// same caller transaction.
///
/// The prior report is debited into the same field/work ledger before the
/// rewrite is sized. This is used by owners that must inspect a selected list
/// for an exact no-op before admitting the candidate rewrite.
pub fn prepare_theme_archive_rewrite_with_prior_report<'source, 'write>(
    source: &'source [u8],
    write: ThemeArchiveWrite<'write>,
    options: DecodeOptions,
    prior_report: Option<DecodeReport>,
) -> Result<PreparedThemeArchiveRewrite<'source, 'write>, DecodeError> {
    let decoded = decode_theme_archive_internal(source, options)?;
    let mut budget = Budget::from_report(options, decoded.report);
    if let Some(prior_report) = prior_report {
        if !prior_report.source_token.matches(source) {
            return Err(DecodeError::invalid(
                "theme rewrite report does not belong to source",
            ));
        }
        budget.add_report(prior_report)?;
    }
    validate_write(write, &mut budget)?;
    let source_matches = account_matches_write(decoded.snapshot, write, &mut budget)?;

    let (inner_bytes, output_bytes) =
        measure_rewrite(source, decoded.preflight, write, &mut budget)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            output_bytes,
            options.max_output_bytes,
        ));
    }

    // The sizing pass above is followed by a different emission shape: the
    // inner message is measured once more, then the wrapper and inner message
    // are copied.  Finally the complete candidate is decoded again through
    // the strict pass and the Buffa projection.  Account for all of those
    // traversals before the output Vec exists.  The old implementation only
    // charged a loose output-byte multiplier and left these field visits to
    // execute/readback, where a tight caller ceiling could fail too late.
    account_emission(
        source,
        decoded.preflight.theme,
        write,
        output_bytes,
        &mut budget,
    )?;
    account_candidate_readback(source, decoded.preflight, write, inner_bytes, &mut budget)?;
    account_candidate_matches_write(decoded.preflight.theme, write, &mut budget)?;
    budget.buffa(output_bytes)?;
    budget.buffa(inner_bytes)?;

    let fields = budget.fields;
    let work_bytes = budget.work_bytes;
    if fields > options.max_fields {
        return Err(DecodeError::resource(
            DecodeLimit::Fields,
            fields,
            options.max_fields,
        ));
    }
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::WorkBytes,
            work_bytes,
            options.max_work_bytes,
        ));
    }
    let retained_bytes = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(|| retained_overflow(options.max_retained_bytes))?;
    if retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::RetainedBytes,
            retained_bytes,
            options.max_retained_bytes,
        ));
    }
    if output_bytes > options.max_scratch_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::ScratchBytes,
            output_bytes,
            options.max_scratch_bytes,
        ));
    }
    if options.max_allocations < 1 {
        return Err(DecodeError::resource(
            DecodeLimit::Allocations,
            1,
            options.max_allocations,
        ));
    }

    let _ = inner_bytes;
    Ok(PreparedThemeArchiveRewrite {
        source,
        write,
        preflight: decoded.preflight,
        requirements: RewriteExecutionRequirements {
            output_bytes,
            fields,
            work_bytes,
            max_depth: budget.max_depth,
            allocations: 1,
            retained_bytes,
            scratch_bytes: output_bytes,
        },
        // A reference-list patch can be a semantic no-op.  In that case the
        // source-preserving emitter retains the original records (including
        // nested unknown fields), so the report must expose an exact no-op
        // rather than treating every selector patch as a change.
        changed: !source_matches,
    })
}

/// Rewrite a complete theme wrapper and return candidate bytes.
pub fn rewrite_theme_archive(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_theme_archive_with_report(source, write, options)?.0)
}

/// Rewrite a complete theme wrapper and return candidate bytes plus exact
/// aggregate accounting.
pub fn rewrite_theme_archive_with_report(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_theme_archive_rewrite(source, write, options)?;
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(RewriteExecutionLimits::exact(requirements))?;
    Ok((output.bytes, output.report))
}

/// Rewrite a complete theme wrapper after a bounded source read that belongs
/// to the same caller transaction.
pub fn rewrite_theme_archive_with_prior_report(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
    prior_report: DecodeReport,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_theme_archive_rewrite_with_prior_report(
        source,
        write,
        options,
        Some(prior_report),
    )?;
    let requirements = prepared.execution_requirements();
    Ok(prepared
        .execute(RewriteExecutionLimits::exact(requirements))?
        .into_bytes())
}

fn validate_write(write: ThemeArchiveWrite<'_>, budget: &mut Budget) -> Result<(), DecodeError> {
    validate_patch_budget(write.legacy, budget)?;
    match write.legacy {
        FieldPatch::Replace(payload) => validate_reference(payload, 3, budget)?,
        FieldPatch::Preserve | FieldPatch::Clear | FieldPatch::ReferenceList { .. } => {},
    }

    validate_patch_budget(write.identifier, budget)?;
    match write.identifier {
        FieldPatch::Replace(payload) => {
            str::from_utf8(payload)
                .map(|_| ())
                .map_err(|_| DecodeError::invalid("replacement theme identifier is not UTF-8"))?;
        },
        FieldPatch::Preserve | FieldPatch::Clear | FieldPatch::ReferenceList { .. } => {},
    }

    validate_patch_budget(write.document, budget)?;
    match write.document {
        FieldPatch::Replace(payload) => validate_reference(payload, 3, budget)?,
        FieldPatch::Preserve | FieldPatch::Clear | FieldPatch::ReferenceList { .. } => {},
    }

    for (index, patch) in write.extensions.iter().copied().enumerate() {
        validate_patch_budget(patch, budget)?;
        match patch {
            FieldPatch::Replace(payload) => {
                validate_theme_extension(payload, EXTENSION_FIELDS[index], 3, budget)?;
            },
            FieldPatch::ReferenceList {
                extension,
                field_number,
                references,
            } => {
                if extension_patch_index(extension) != index {
                    return Err(DecodeError::invalid(
                        "theme reference-list rewrite targets the wrong extension",
                    ));
                }
                validate_reference_list_patch(extension, field_number, references, budget)?;
            },
            FieldPatch::Preserve | FieldPatch::Clear => {},
        }
    }
    Ok(())
}

fn validate_reference_list_patch(
    extension: ThemeExtension,
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if !extension_reference_field(extension, field_number) {
        return Err(DecodeError::invalid(format!(
            "field {field_number} is not a TSP.Reference list in this theme extension"
        )));
    }
    for reference in references {
        if reference.identifier == 0 {
            return Err(DecodeError::invalid(
                "TSP.Reference.identifier must be non-zero",
            ));
        }
        let encoded = encoded_reference_field_len(field_number, *reference);
        budget.field()?;
        budget.charge_work(encoded)?;
    }
    Ok(())
}

fn validate_patch_budget(patch: FieldPatch<'_>, budget: &mut Budget) -> Result<(), DecodeError> {
    if let FieldPatch::Replace(payload) = patch {
        if payload.len() > budget.options.max_output_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::OutputBytes,
                payload.len(),
                budget.options.max_output_bytes,
            ));
        }
        budget.charge_work(payload.len())?;
    }
    Ok(())
}
