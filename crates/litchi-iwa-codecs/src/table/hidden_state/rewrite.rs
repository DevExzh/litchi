use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, HiddenStateExtentSnapshot,
    HiddenStatesOwnerSnapshot, MAX_CONSTRUCTED_STATES, MAX_RECURSION, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteIndexPlan, RowOrColumnStateSnapshot,
    SOURCE_REWRITE_AGGREGATE_FIELD_PASS_BOUND, SOURCE_REWRITE_RAW_PASS_BOUND, TableInfoSnapshot,
    TableModelSnapshot, build_rewrite_index_plan, cross_check_extent, cross_check_owner,
    cross_check_row_state, cross_check_table_info, cross_check_table_model,
    decode_hidden_state_extent, decode_hidden_states_owner, decode_row_or_column_state,
    decode_table_info, decode_table_model, emit_rewrite, fmt, measure_rewrite, new_match_marks,
    parse_extent, parse_owner, parse_row_state, parse_table_info, parse_table_model,
    validate_desired, validate_extent_desired, validate_input, validate_owner_desired,
    validate_row_state_desired, validate_table_info_desired, validate_table_model_desired,
};

/// Candidate bytes and exact execution report.
#[derive(Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: DecodeReport,
}

impl fmt::Debug for RewriteOutput {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("RewriteOutput")
            .field("bytes_len", &self.bytes.len())
            .field("report", &self.report)
            .finish()
    }
}

impl RewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    #[must_use]
    pub fn output(&self) -> &[u8] {
        self.bytes()
    }

    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }
}

/// Prepared source-preserving rewrite of one hidden-state graph message.
#[derive(Clone)]
pub struct PreparedRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) kind: RewriteKind,
    pub(super) desired: RewriteDesired,
    pub(super) index_plan: RewriteIndexPlan,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) report: DecodeReport,
}

impl fmt::Debug for PreparedRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedRewrite")
            .field("kind", &self.kind)
            .field("requirements", &self.requirements)
            .field("report", &self.report)
            .finish()
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum RewriteKind {
    TableInfo,
    TableModel,
    HiddenStatesOwner,
    HiddenStateExtent,
    RowOrColumnState,
}

#[derive(Debug, Clone)]
pub(super) enum RewriteDesired {
    TableInfo(TableInfoSnapshot),
    TableModel(TableModelSnapshot),
    HiddenStatesOwner(HiddenStatesOwnerSnapshot),
    HiddenStateExtent(HiddenStateExtentSnapshot),
    RowOrColumnState(RowOrColumnStateSnapshot),
}

impl<'source> PreparedRewrite<'source> {
    /// Return the preparation report.
    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.report
    }

    /// Return conservative ceilings that execution will consume.
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute after caller-supplied ceilings pass.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| DecodeError::allocation(self.requirements.output_bytes))?;
        let mut matched = new_match_marks(&self.index_plan)?;
        emit_rewrite(
            self.source,
            self.kind,
            &self.desired,
            &self.index_plan,
            &mut matched,
            &mut output,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::projection());
        }
        let verify_options = DecodeOptions::new(
            output.len().max(1),
            output.len().max(1),
            limits.fields,
            limits.work_bytes,
            limits.max_depth.min(MAX_RECURSION),
            limits.states,
        )
        .with_max_allocations(limits.allocations)
        .with_max_retained_bytes(limits.retained_bytes)
        .with_max_scratch_bytes(limits.scratch_bytes);
        let kind = self.kind;
        let desired = self.desired;
        let verified = match (kind, desired) {
            (RewriteKind::TableInfo, RewriteDesired::TableInfo(value)) => {
                decode_table_info(&output, verify_options)? == value
            },
            (RewriteKind::TableModel, RewriteDesired::TableModel(value)) => {
                decode_table_model(&output, verify_options)? == value
            },
            (RewriteKind::HiddenStatesOwner, RewriteDesired::HiddenStatesOwner(value)) => {
                decode_hidden_states_owner(&output, verify_options)? == value
            },
            (RewriteKind::HiddenStateExtent, RewriteDesired::HiddenStateExtent(value)) => {
                decode_hidden_state_extent(&output, verify_options)? == value
            },
            (RewriteKind::RowOrColumnState, RewriteDesired::RowOrColumnState(value)) => {
                decode_row_or_column_state(&output, verify_options)? == value
            },
            _ => return Err(DecodeError::projection()),
        };
        if !verified {
            return Err(DecodeError::projection());
        }
        Ok(RewriteOutput {
            bytes: output,
            report: self.report,
        })
    }
}

/// Prepare a source-preserving table-info rewrite.
pub fn prepare_table_info_rewrite<'source>(
    source: &'source [u8],
    desired: &TableInfoSnapshot,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_table_info_desired(desired, options)?;
    prepare_rewrite(
        source,
        RewriteKind::TableInfo,
        RewriteDesired::TableInfo(desired.clone()),
        options,
    )
}

/// Prepare a source-preserving table-model rewrite.
pub fn prepare_table_model_rewrite<'source>(
    source: &'source [u8],
    desired: &TableModelSnapshot,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_table_model_desired(desired, options)?;
    prepare_rewrite(
        source,
        RewriteKind::TableModel,
        RewriteDesired::TableModel(desired.clone()),
        options,
    )
}

/// Prepare a source-preserving hidden-state owner rewrite.
pub fn prepare_hidden_states_owner_rewrite<'source>(
    source: &'source [u8],
    desired: &HiddenStatesOwnerSnapshot,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_owner_desired(desired, options)?;
    prepare_rewrite(
        source,
        RewriteKind::HiddenStatesOwner,
        RewriteDesired::HiddenStatesOwner(desired.clone()),
        options,
    )
}

/// Prepare a source-preserving extent rewrite.
pub fn prepare_hidden_state_extent_rewrite<'source>(
    source: &'source [u8],
    desired: &HiddenStateExtentSnapshot,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_extent_desired(desired, options)?;
    prepare_rewrite(
        source,
        RewriteKind::HiddenStateExtent,
        RewriteDesired::HiddenStateExtent(desired.clone()),
        options,
    )
}

/// Prepare a source-preserving row/column state rewrite.
pub fn prepare_row_or_column_state_rewrite<'source>(
    source: &'source [u8],
    desired: RowOrColumnStateSnapshot,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_row_state_desired(options)?;
    prepare_rewrite(
        source,
        RewriteKind::RowOrColumnState,
        RewriteDesired::RowOrColumnState(desired),
        options,
    )
}

/// Rewrite one table-info payload and return candidate bytes plus accounting.
pub fn rewrite_table_info(
    source: &[u8],
    desired: &TableInfoSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_table_info_rewrite(source, desired, options)?;
    let limits = RewriteExecutionLimits::exact(prepared.execution_requirements());
    prepared.execute(limits)
}

/// Rewrite one table-model payload and return candidate bytes plus accounting.
pub fn rewrite_table_model(
    source: &[u8],
    desired: &TableModelSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_table_model_rewrite(source, desired, options)?;
    let limits = RewriteExecutionLimits::exact(prepared.execution_requirements());
    prepared.execute(limits)
}

/// Rewrite one hidden-state owner payload and return candidate bytes plus accounting.
pub fn rewrite_hidden_states_owner(
    source: &[u8],
    desired: &HiddenStatesOwnerSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_hidden_states_owner_rewrite(source, desired, options)?;
    let limits = RewriteExecutionLimits::exact(prepared.execution_requirements());
    prepared.execute(limits)
}

/// Rewrite one extent payload and return candidate bytes plus accounting.
pub fn rewrite_hidden_state_extent(
    source: &[u8],
    desired: &HiddenStateExtentSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_hidden_state_extent_rewrite(source, desired, options)?;
    let limits = RewriteExecutionLimits::exact(prepared.execution_requirements());
    prepared.execute(limits)
}

/// Rewrite one row/column state payload and return candidate bytes plus accounting.
pub fn rewrite_row_or_column_state(
    source: &[u8],
    desired: RowOrColumnStateSnapshot,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_row_or_column_state_rewrite(source, desired, options)?;
    let limits = RewriteExecutionLimits::exact(prepared.execution_requirements());
    prepared.execute(limits)
}

fn prepare_rewrite<'source>(
    source: &'source [u8],
    kind: RewriteKind,
    desired: RewriteDesired,
    options: DecodeOptions,
) -> Result<PreparedRewrite<'source>, DecodeError> {
    validate_input(source, options)?;
    let desired_accounting = validate_desired(&desired, options)?;
    let mut budget = Budget::new(options);
    match kind {
        RewriteKind::TableInfo => {
            let parsed = parse_table_info(source, options, &mut budget)?;
            cross_check_table_info(source, &parsed, options)?;
        },
        RewriteKind::TableModel => {
            let parsed = parse_table_model(source, options, &mut budget)?;
            cross_check_table_model(source, &parsed, options)?;
        },
        RewriteKind::HiddenStatesOwner => {
            let parsed = parse_owner(source, options, &mut budget, 1)?;
            cross_check_owner(source, &parsed, options)?;
        },
        RewriteKind::HiddenStateExtent => {
            let parsed = parse_extent(source, options, &mut budget, 1)?;
            cross_check_extent(source, &parsed, options)?;
        },
        RewriteKind::RowOrColumnState => {
            let parsed = parse_row_state(source, options, &mut budget, 1)?;
            cross_check_row_state(source, &parsed, options)?;
        },
    }
    let index_plan = build_rewrite_index_plan(&desired)?;
    let (output_bytes, verification) = measure_rewrite(
        source,
        kind,
        &desired,
        &index_plan,
        options.max_fields.max(32),
    )?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    // Aggregate the strict source admission and every raw source-preserving
    // visit before adding the strict candidate admission. The five source
    // passes used by the old estimate were incomplete for matched rows; this
    // complete callgraph bound also scales with unknown UUID/group fields.
    let fields = budget
        .fields
        .checked_mul(SOURCE_REWRITE_AGGREGATE_FIELD_PASS_BOUND)
        .and_then(|value| value.checked_add(verification.fields))
        .ok_or_else(DecodeError::projection)?;
    if fields > options.max_fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        }));
    }
    let raw_source_work_bytes = source
        .len()
        .checked_mul(SOURCE_REWRITE_RAW_PASS_BOUND)
        .and_then(|value| value.checked_mul(2))
        .ok_or_else(DecodeError::projection)?;
    let output_write_work_bytes = output_bytes
        .checked_mul(2)
        .ok_or_else(DecodeError::projection)?;
    let work_bytes = budget
        .work_bytes
        .checked_add(raw_source_work_bytes)
        .and_then(|value| value.checked_add(output_write_work_bytes))
        .and_then(|value| value.checked_add(desired_accounting.match_work_bytes))
        .and_then(|value| value.checked_add(verification.work_bytes))
        .ok_or_else(DecodeError::projection)?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let retained_bytes = source
        .len()
        .checked_add(output_bytes)
        .and_then(|value| value.checked_add(budget.retained_bytes))
        .and_then(|value| value.checked_add(desired_accounting.owned_bytes))
        .and_then(|value| value.checked_add(verification.retained_bytes))
        .ok_or_else(DecodeError::projection)?;
    if retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
            observed: retained_bytes,
            maximum: options.max_retained_bytes,
        }));
    }
    let execution_scratch = output_bytes
        .checked_add(desired_accounting.match_bytes)
        .and_then(|value| value.checked_add(verification.scratch_bytes))
        .ok_or_else(DecodeError::projection)?;
    // Source and candidate scanners charge scratch cumulatively in their
    // local budgets, while output and match storage are live only during the
    // execution phase and overlap the candidate scanner. Charge the larger
    // of that scanner total and the peak execution working set.
    let scanner_scratch = budget
        .scratch_bytes
        .checked_add(verification.scratch_bytes)
        .ok_or_else(DecodeError::projection)?;
    let scratch_bytes = scanner_scratch.max(execution_scratch);
    if scratch_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
            observed: scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    let allocations = budget
        .allocations
        .checked_add(desired_accounting.allocations)
        .and_then(|value| value.checked_add(desired_accounting.match_allocations))
        .and_then(|value| value.checked_add(verification.allocations))
        .and_then(|value| value.checked_add(8))
        .ok_or_else(DecodeError::projection)?;
    if allocations > options.max_allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: allocations,
            maximum: options.max_allocations,
        }));
    }
    let states = budget
        .states
        .checked_add(desired_accounting.states)
        .ok_or_else(DecodeError::projection)?;
    if states > options.max_states.min(MAX_CONSTRUCTED_STATES) {
        return Err(DecodeError::limit(DecodeLimit::States {
            observed: states,
            maximum: options.max_states.min(MAX_CONSTRUCTED_STATES),
        }));
    }
    let max_depth = budget.max_depth.max(2).max(verification.max_depth);
    if max_depth > options.recursion_limit.min(MAX_RECURSION) {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: max_depth,
            maximum: options.recursion_limit.min(MAX_RECURSION),
        }));
    }
    let report = DecodeReport {
        input_bytes: source.len(),
        output_bytes,
        fields,
        work_bytes,
        max_depth,
        states,
        allocations,
        retained_bytes,
        scratch_bytes,
    };
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth: report.max_depth.max(verification.max_depth),
        states: report.states,
        allocations,
        retained_bytes,
        scratch_bytes,
    };
    Ok(PreparedRewrite {
        source,
        kind,
        desired,
        index_plan,
        requirements,
        report,
    })
}

fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    for (observed, maximum, limit) in [
        (
            requirements.output_bytes,
            limits.output_bytes,
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes,
                maximum: limits.output_bytes,
            },
        ),
        (
            requirements.fields,
            limits.fields,
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: limits.fields,
            },
        ),
        (
            requirements.work_bytes,
            limits.work_bytes,
            DecodeLimit::WorkBytes {
                observed: requirements.work_bytes,
                maximum: limits.work_bytes,
            },
        ),
        (
            requirements.states,
            limits.states,
            DecodeLimit::States {
                observed: requirements.states,
                maximum: limits.states,
            },
        ),
        (
            requirements.allocations,
            limits.allocations,
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: limits.allocations,
            },
        ),
        (
            requirements.retained_bytes,
            limits.retained_bytes,
            DecodeLimit::RetainedBytes {
                observed: requirements.retained_bytes,
                maximum: limits.retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            limits.scratch_bytes,
            DecodeLimit::ScratchBytes {
                observed: requirements.scratch_bytes,
                maximum: limits.scratch_bytes,
            },
        ),
    ] {
        if observed > maximum {
            return Err(DecodeError::limit(limit));
        }
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    Ok(())
}
