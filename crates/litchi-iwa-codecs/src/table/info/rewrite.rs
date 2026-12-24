use super::{
    Budget, DecodeError, DecodeOptions, TableInfoLockWrite, TableInfoSnapshot, WireResourceLimit,
    adjusted_field_count, append_rewrite_bytes, decode_table_info_with_budget,
    effective_lock_value, emit_lock_rewrite, measure_lock_rewrite, reserve_rewrite_output,
    validate_decode_input,
};

/// Presence-aware lock rewrite request accepted by the prepared codec.
pub type TableInfoLockStateWrite = TableInfoLockWrite;

/// Aggregate accounting produced by a prepared `TableInfo` lock rewrite.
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
    pub(super) source_fingerprint: u64,
}

impl RewriteReport {
    /// Source bytes inspected during preparation.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Exact candidate bytes emitted by execution.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate strict field visits charged by the prepared operation.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate wire work charged by the prepared operation.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum strict wire depth observed by the prepared operation.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Number of logical output reservations required by execution.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Candidate bytes retained by the returned output.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Logical scratch bytes traversed or retained during the operation.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether the requested lock representation differs from the source.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    /// Stable FNV-1a fingerprint of the prepared source payload.
    #[must_use]
    pub const fn source_fingerprint(self) -> u64 {
        self.source_fingerprint
    }
}

/// Exact accounting ceilings required by a prepared lock rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Return ceilings that accept exactly these requirements.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            input_bytes: self.input_bytes,
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    /// Compatibility spelling used by package transaction owners.
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }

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
}

/// Caller-provided ceilings replayed before the output buffer is allocated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from prepared requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Start with no additional execution restriction.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            input_bytes: usize::MAX,
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn with_input_bytes(mut self, maximum: usize) -> Self {
        self.input_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_output_bytes(mut self, maximum: usize) -> Self {
        self.output_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_fields(mut self, maximum: usize) -> Self {
        self.fields = maximum;
        self
    }

    #[must_use]
    pub const fn with_work_bytes(mut self, maximum: usize) -> Self {
        self.work_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.max_depth = maximum;
        self
    }

    #[must_use]
    pub const fn with_allocations(mut self, maximum: usize) -> Self {
        self.allocations = maximum;
        self
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, maximum: usize) -> Self {
        self.retained_bytes = maximum;
        self
    }

    #[must_use]
    pub const fn with_scratch_bytes(mut self, maximum: usize) -> Self {
        self.scratch_bytes = maximum;
        self
    }
}

/// Candidate bytes and the report produced by one prepared execution.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    report: RewriteReport,
}

impl RewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Compatibility aliases with an explicit TableInfo lock prefix.
pub type TableInfoLockRewriteReport = RewriteReport;
pub type TableInfoLockRewriteRequirements = RewriteExecutionRequirements;
pub type TableInfoLockRewriteLimits = RewriteExecutionLimits;
pub type TableInfoLockRewriteOutput = RewriteOutput;

/// Borrowed, strictly preflighted `TSD.DrawableArchive.locked` rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedTableInfoLockRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) write: TableInfoLockWrite,
    target_locked: Option<bool>,
    pub(super) options: DecodeOptions,
    report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) current: TableInfoSnapshot,
}

impl<'source> PreparedTableInfoLockRewrite<'source> {
    /// Return preparation accounting without allocating candidate output.
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.report
    }

    /// Return exact ceilings consumed by execution.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Return the stable source fingerprint captured at preparation time.
    #[must_use]
    pub const fn source_fingerprint(&self) -> u64 {
        self.report.source_fingerprint
    }

    /// Execute after replaying every prepared ceiling.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_rewrite_execution_limits(self.requirements, limits)?;
        let mut output = reserve_rewrite_output(self.requirements.output_bytes)?;
        if self.report.changed {
            emit_lock_rewrite(self.source, self.write, self.options, &mut output)?;
        } else {
            append_rewrite_bytes(&mut output, self.source)?;
        }
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }

        if self.report.changed {
            // Candidate readback was measured during preparation. Reuse the
            // exact prepared resource ceilings instead of resetting the
            // allocation/retained/scratch axes to unbounded values.
            let readback_options = DecodeOptions::for_source(&output)
                .with_max_output_bytes(output.len())
                .with_max_allocations(self.requirements.allocations)
                .with_max_retained_bytes(self.requirements.retained_bytes)
                .with_max_scratch_bytes(self.requirements.scratch_bytes);
            validate_decode_input(&output, readback_options)?;
            let mut readback_budget = Budget::new(readback_options);
            let readback = decode_table_info_with_budget(
                &output,
                readback_options,
                &mut readback_budget,
                false,
            )?;
            if readback.locked() != self.target_locked
                || readback.table_model() != self.current.table_model()
            {
                return Err(DecodeError::projection());
            }
        } else if self.current.locked() != self.target_locked {
            return Err(DecodeError::projection());
        }

        Ok(RewriteOutput {
            bytes: output,
            report: self.report,
        })
    }
}

/// Prepare a strict raw-preserving lock rewrite without allocating output.
pub fn prepare_table_info_lock_rewrite<'source>(
    source: &'source [u8],
    write: impl Into<TableInfoLockWrite>,
    options: DecodeOptions,
) -> Result<PreparedTableInfoLockRewrite<'source>, DecodeError> {
    let write = write.into();
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    let current = decode_table_info_with_budget(source, options, &mut budget, false)?;
    if write
        .expected_fingerprint()
        .is_some_and(|expected| expected != table_info_source_fingerprint(source))
    {
        return Err(DecodeError::fingerprint_mismatch());
    }

    let target_locked = effective_lock_value(current.locked(), write);
    let changed = target_locked != current.locked();
    let source_fields = budget.fields;
    let output_bytes = if changed {
        let measure = measure_lock_rewrite(source, write, options, &mut budget)?;
        let output_bytes = measure.output_bytes;
        if output_bytes > options.max_output_bytes {
            return Err(DecodeError::output_limit(
                output_bytes,
                options.max_output_bytes,
            ));
        }

        // Candidate readback is charged before execution.  Its field count
        // differs only by the selected optional lock field; all unknown and
        // required source framing is retained byte-for-byte.
        let candidate_fields =
            adjusted_field_count(source_fields, current.locked(), target_locked)?;
        budget.charge_fields(candidate_fields)?;
        budget.charge_message(output_bytes)?;
        budget.charge_message(measure.drawable_bytes)?;
        budget.charge_message(measure.model_bytes)?;

        // Execution scans only the root and selected drawable before writing;
        // charge that traversal while no candidate buffer exists.
        let _ = measure_lock_rewrite(source, write, options, &mut budget)?;
        output_bytes
    } else {
        if source.len() > options.max_output_bytes {
            return Err(DecodeError::output_limit(
                source.len(),
                options.max_output_bytes,
            ));
        }
        source.len()
    };

    let scratch_bytes = if changed {
        source
            .len()
            .checked_add(output_bytes)
            .ok_or_else(DecodeError::projection)?
    } else {
        source.len()
    };
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields: budget.fields,
        work_bytes: budget.work_bytes,
        max_depth: budget.max_depth,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes,
    };
    check_prepare_rewrite_limits(requirements, options)?;
    let report = RewriteReport {
        input_bytes: source.len(),
        output_bytes,
        fields: requirements.fields,
        work_bytes: requirements.work_bytes,
        max_depth: requirements.max_depth,
        allocations: requirements.allocations,
        retained_bytes: requirements.retained_bytes,
        scratch_bytes: requirements.scratch_bytes,
        changed,
        source_fingerprint: table_info_source_fingerprint(source),
    };
    Ok(PreparedTableInfoLockRewrite {
        source,
        write,
        target_locked,
        options,
        report,
        requirements,
        current,
    })
}

/// Prepare a lock rewrite guarded by a complete-source fingerprint.
pub fn prepare_table_info_lock_rewrite_with_fingerprint<'source>(
    source: &'source [u8],
    expected_fingerprint: u64,
    write: impl Into<TableInfoLockWrite>,
    options: DecodeOptions,
) -> Result<PreparedTableInfoLockRewrite<'source>, DecodeError> {
    prepare_table_info_lock_rewrite(
        source,
        TableInfoLockWrite::with_fingerprint(expected_fingerprint, write),
        options,
    )
}

/// One-shot strict lock rewrite through the prepared contract.
pub fn rewrite_table_info_lock(
    source: &[u8],
    write: impl Into<TableInfoLockWrite>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let prepared = prepare_table_info_lock_rewrite(source, write, options)?;
    Ok(prepared
        .execute(prepared.execution_requirements().exact())?
        .into_bytes())
}

/// One-shot lock rewrite returning exact aggregate accounting.
pub fn rewrite_table_info_lock_with_report(
    source: &[u8],
    write: impl Into<TableInfoLockWrite>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_table_info_lock_rewrite(source, write, options)?;
    let output = prepared.execute(prepared.execution_requirements().exact())?;
    let report = output.report();
    Ok((output.into_bytes(), report))
}

/// Stable allocation-free fingerprint for a complete TableInfo payload.
#[must_use]
pub fn table_info_source_fingerprint(source: &[u8]) -> u64 {
    let mut fingerprint = 14_695_981_039_346_656_037u64;
    for byte in source {
        fingerprint ^= u64::from(*byte);
        fingerprint = fingerprint.wrapping_mul(1_099_511_628_211u64);
    }
    fingerprint
}

/// Compatibility spelling used by prepared package owners.
#[must_use]
pub fn table_info_fingerprint(source: &[u8]) -> u64 {
    table_info_source_fingerprint(source)
}

fn check_prepare_rewrite_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    check_rewrite_execution_limits(
        requirements,
        RewriteExecutionLimits {
            input_bytes: options.max_message_bytes,
            output_bytes: options.max_output_bytes,
            fields: options.max_fields,
            work_bytes: options.max_work_bytes,
            max_depth: options.recursion_limit,
            allocations: options.max_allocations,
            retained_bytes: options.max_retained_bytes,
            scratch_bytes: options.max_scratch_bytes,
        },
    )
}

fn check_rewrite_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.input_bytes > limits.input_bytes {
        return Err(DecodeError::wire_resource_limit_error(
            WireResourceLimit::Bytes {
                observed: Some(requirements.input_bytes),
                maximum: Some(limits.input_bytes),
            },
        ));
    }
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::output_limit(
            requirements.output_bytes,
            limits.output_bytes,
        ));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::field_limit(requirements.fields, limits.fields));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::work_limit(
            requirements.work_bytes,
            limits.work_bytes,
        ));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::wire_resource_limit_error(
            WireResourceLimit::Nesting {
                observed: Some(requirements.max_depth),
                maximum: Some(limits.max_depth),
            },
        ));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::allocation_limit(
            requirements.allocations,
            limits.allocations,
        ));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::retained_limit(
            requirements.retained_bytes,
            limits.retained_bytes,
        ));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::scratch_limit(
            requirements.scratch_bytes,
            limits.scratch_bytes,
        ));
    }
    Ok(())
}
