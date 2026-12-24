use core::mem::size_of;

use super::{
    AdditionSaveTokenBatch, Batch, CombinedSaveTokenBatch, InvalidReason, RemovalBatch,
    RemovalMatchCount, RemovalSaveTokenBatch, RewriteError, RewriteLimit, SaveTokenBatch,
    SaveTokenMatch, SelectorCount, selector_count,
};

/// Exact aggregate consumption and allocation evidence.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) components_scanned: usize,
    pub(super) components_changed: usize,
    pub(super) references_scanned: usize,
    pub(super) source_references_scanned: usize,
    pub(super) additions: usize,
    pub(super) removals: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

macro_rules! report_accessors {
    ($(($name:ident, $ty:ty)),+ $(,)?) => {$(
        #[must_use]
        pub const fn $name(self) -> $ty { self.$name }
    )+};
}

impl RewriteReport {
    report_accessors!(
        (input_bytes, usize),
        (output_bytes, usize),
        (fields, usize),
        (work_bytes, usize),
        (max_depth, u32),
        (components_scanned, usize),
        (components_changed, usize),
        (references_scanned, usize),
        (source_references_scanned, usize),
        (additions, usize),
        (removals, usize),
        (allocations, usize),
        (retained_bytes, usize),
        (scratch_bytes, usize)
    );
}

/// Verified owned candidate plus its exact report.
#[derive(Debug, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: RewriteReport,
}

/// Exact resources required by the allocation-bearing PackageMetadata phase.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) components: usize,
    pub(super) references: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

macro_rules! execution_requirement_accessors {
    ($(($name:ident, $ty:ty)),+ $(,)?) => {$(
        #[must_use]
        pub const fn $name(self) -> $ty { self.$name }
    )+};
}

impl RewriteExecutionRequirements {
    execution_requirement_accessors!(
        (output_bytes, usize),
        (fields, usize),
        (work_bytes, usize),
        (components, usize),
        (references, usize),
        (allocations, usize),
        (retained_bytes, usize),
        (scratch_bytes, usize)
    );

    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            max_output_bytes: self.output_bytes,
            max_fields: self.fields,
            max_work_bytes: self.work_bytes,
            max_components: self.components,
            max_references: self.references,
            max_allocations: self.allocations,
            max_retained_bytes: self.retained_bytes,
            max_scratch_bytes: self.scratch_bytes,
        }
    }
}

/// Independent finite limits for executing a prepared rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub max_output_bytes: usize,
    pub max_fields: usize,
    pub max_work_bytes: usize,
    pub max_components: usize,
    pub max_references: usize,
    pub max_allocations: usize,
    pub max_retained_bytes: usize,
    pub max_scratch_bytes: usize,
}

impl RewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }
}

pub(super) fn scan_state_scratch_bytes(batch: Batch<'_>) -> Result<usize, RewriteError> {
    selector_count(batch)
        .checked_mul(size_of::<SelectorCount>())
        .and_then(|bytes| {
            batch
                .object_uuids
                .len()
                .checked_add(batch.external_references.len())
                .and_then(|matches| matches.checked_mul(size_of::<usize>()))
                .and_then(|matches| bytes.checked_add(matches))
        })
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

pub(super) fn scan_state_allocations(batch: Batch<'_>) -> Result<usize, RewriteError> {
    [
        selector_count(batch),
        batch.object_uuids.len(),
        batch.external_references.len(),
    ]
    .into_iter()
    .try_fold(0usize, |total, amount| {
        total
            .checked_add(usize::from(amount != 0))
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
    })
}

fn save_token_state_scratch_bytes(batch: SaveTokenBatch<'_>) -> Result<usize, RewriteError> {
    batch
        .components
        .len()
        .checked_mul(size_of::<SaveTokenMatch>())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

fn save_token_state_allocations(batch: SaveTokenBatch<'_>) -> usize {
    usize::from(!batch.components.is_empty())
}

pub(super) fn save_token_execution_requirements(
    batch: SaveTokenBatch<'_>,
    output_size: usize,
    predicted: RewriteReport,
) -> Result<RewriteExecutionRequirements, RewriteError> {
    let verification_scratch = save_token_state_scratch_bytes(batch)?;
    let verification_allocations = save_token_state_allocations(batch);
    Ok(RewriteExecutionRequirements {
        output_bytes: output_size,
        fields: predicted.fields,
        work_bytes: predicted.work_bytes,
        components: predicted.components_scanned,
        references: predicted.references_scanned,
        allocations: verification_allocations
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        retained_bytes: output_size,
        scratch_bytes: output_size
            .checked_add(verification_scratch)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    })
}

pub(super) fn combined_save_token_execution_requirements(
    batch: CombinedSaveTokenBatch<'_>,
    output_size: usize,
    predicted: RewriteReport,
) -> Result<RewriteExecutionRequirements, RewriteError> {
    let removal_scratch = removal_state_scratch_bytes(batch.removals())?;
    let verification_scratch = scan_state_scratch_bytes(batch.additions())?
        .checked_add(save_token_state_scratch_bytes(batch.save_tokens())?)
        .and_then(|value| value.checked_add(removal_scratch))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let removal_allocations = removal_state_allocations(batch.removals())?;
    let verification_allocations = scan_state_allocations(batch.additions())?
        .checked_add(save_token_state_allocations(batch.save_tokens()))
        .and_then(|value| value.checked_add(removal_allocations))
        .and_then(|value| value.checked_add(1))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    Ok(RewriteExecutionRequirements {
        output_bytes: output_size,
        fields: predicted.fields,
        work_bytes: predicted.work_bytes,
        components: predicted.components_scanned,
        references: predicted.references_scanned,
        allocations: verification_allocations,
        retained_bytes: output_size,
        scratch_bytes: output_size
            .checked_add(verification_scratch)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    })
}

pub(super) fn addition_save_token_execution_requirements(
    batch: AdditionSaveTokenBatch<'_>,
    output_size: usize,
    predicted: RewriteReport,
) -> Result<RewriteExecutionRequirements, RewriteError> {
    let verification_scratch = scan_state_scratch_bytes(batch.additions)?
        .checked_add(save_token_state_scratch_bytes(batch.save_tokens)?)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let verification_allocations = scan_state_allocations(batch.additions)?
        .checked_add(save_token_state_allocations(batch.save_tokens))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    Ok(RewriteExecutionRequirements {
        output_bytes: output_size,
        fields: predicted.fields,
        work_bytes: predicted.work_bytes,
        components: predicted.components_scanned,
        references: predicted.references_scanned,
        allocations: verification_allocations
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        retained_bytes: output_size,
        scratch_bytes: output_size
            .checked_add(verification_scratch)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    })
}

pub(super) fn removal_save_token_execution_requirements(
    batch: RemovalSaveTokenBatch<'_>,
    output_size: usize,
    predicted: RewriteReport,
) -> Result<RewriteExecutionRequirements, RewriteError> {
    let verification_scratch = removal_state_scratch_bytes(batch.removals)?
        .checked_add(save_token_state_scratch_bytes(batch.save_tokens)?)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let verification_allocations = removal_state_allocations(batch.removals)?
        .checked_add(save_token_state_allocations(batch.save_tokens))
        .and_then(|count| count.checked_add(1))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    Ok(RewriteExecutionRequirements {
        output_bytes: output_size,
        fields: predicted.fields,
        work_bytes: predicted.work_bytes,
        components: predicted.components_scanned,
        references: predicted.references_scanned,
        allocations: verification_allocations,
        retained_bytes: output_size,
        scratch_bytes: output_size
            .checked_add(verification_scratch)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    })
}

fn removal_state_scratch_bytes(batch: RemovalBatch<'_>) -> Result<usize, RewriteError> {
    let selector_count = batch
        .object_uuids
        .len()
        .checked_add(
            batch
                .external_references
                .len()
                .checked_mul(2)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )
        .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    selector_count
        .checked_mul(size_of::<SelectorCount>())
        .and_then(|bytes| {
            batch
                .object_uuids
                .len()
                .checked_mul(size_of::<RemovalMatchCount>())
                .and_then(|object_bytes| bytes.checked_add(object_bytes))
        })
        .and_then(|bytes| {
            batch
                .external_references
                .len()
                .checked_mul(size_of::<RemovalMatchCount>())
                .and_then(|external_bytes| bytes.checked_add(external_bytes))
        })
        .and_then(|bytes| {
            batch
                .data_reference_owners
                .len()
                .checked_mul(size_of::<RemovalMatchCount>())
                .and_then(|owner_bytes| bytes.checked_add(owner_bytes))
        })
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

fn removal_state_allocations(batch: RemovalBatch<'_>) -> Result<usize, RewriteError> {
    let selector_count = batch
        .object_uuids
        .len()
        .checked_add(
            batch
                .external_references
                .len()
                .checked_mul(2)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )
        .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    usize::from(selector_count != 0)
        .checked_add(usize::from(!batch.object_uuids.is_empty()))
        .and_then(|count| count.checked_add(usize::from(!batch.external_references.is_empty())))
        .and_then(|count| count.checked_add(usize::from(!batch.data_reference_owners.is_empty())))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

pub(super) fn preflight_execution(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), RewriteError> {
    macro_rules! limited {
        ($field:ident, $maximum:ident, $variant:ident) => {
            if requirements.$field > limits.$maximum {
                return Err(RewriteError::limited(RewriteLimit::$variant {
                    observed: requirements.$field,
                    maximum: limits.$maximum,
                }));
            }
        };
    }
    limited!(output_bytes, max_output_bytes, OutputBytes);
    limited!(fields, max_fields, Fields);
    limited!(work_bytes, max_work_bytes, Work);
    limited!(components, max_components, Components);
    limited!(references, max_references, References);
    if requirements.allocations > limits.max_allocations
        || requirements.retained_bytes > limits.max_retained_bytes
        || requirements.scratch_bytes > limits.max_scratch_bytes
    {
        return Err(RewriteError::allocation(
            requirements.retained_bytes.max(requirements.scratch_bytes),
        ));
    }
    Ok(())
}

pub(super) fn validate_execution_report(
    report: RewriteReport,
    requirements: RewriteExecutionRequirements,
) -> Result<(), RewriteError> {
    if report.output_bytes != requirements.output_bytes
        || report.fields != requirements.fields
        || report.work_bytes != requirements.work_bytes
        || report.components_scanned != requirements.components
        || report.references_scanned != requirements.references
        || report.allocations != requirements.allocations
        || report.retained_bytes != requirements.retained_bytes
        || report.scratch_bytes > requirements.scratch_bytes
    {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }
    Ok(())
}

pub(super) fn subtract_report(
    total: RewriteReport,
    baseline: RewriteReport,
) -> Result<RewriteReport, RewriteError> {
    macro_rules! sub {
        ($field:ident) => {
            total
                .$field
                .checked_sub(baseline.$field)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?
        };
    }
    Ok(RewriteReport {
        input_bytes: 0,
        output_bytes: sub!(output_bytes),
        fields: sub!(fields),
        work_bytes: sub!(work_bytes),
        max_depth: total.max_depth,
        components_scanned: sub!(components_scanned),
        components_changed: sub!(components_changed),
        references_scanned: sub!(references_scanned),
        source_references_scanned: sub!(source_references_scanned),
        additions: 0,
        removals: 0,
        allocations: sub!(allocations),
        retained_bytes: sub!(retained_bytes),
        scratch_bytes: sub!(scratch_bytes),
    })
}

pub(super) fn add_reports(
    left: RewriteReport,
    right: RewriteReport,
) -> Result<RewriteReport, RewriteError> {
    macro_rules! add {
        ($field:ident) => {
            left.$field
                .checked_add(right.$field)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?
        };
    }
    Ok(RewriteReport {
        input_bytes: left.input_bytes.max(right.input_bytes),
        output_bytes: add!(output_bytes),
        fields: add!(fields),
        work_bytes: add!(work_bytes),
        max_depth: left.max_depth.max(right.max_depth),
        components_scanned: add!(components_scanned),
        components_changed: add!(components_changed),
        references_scanned: add!(references_scanned),
        source_references_scanned: add!(source_references_scanned),
        additions: left.additions.max(right.additions),
        removals: left.removals.max(right.removals),
        allocations: add!(allocations),
        retained_bytes: add!(retained_bytes),
        scratch_bytes: add!(scratch_bytes),
    })
}
