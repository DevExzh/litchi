use super::{
    CustomFormatListWrite, CustomFormatWrite, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, condition_canonical_len, custom_format_canonical_len,
    format_struct_canonical_fields, format_struct_canonical_len, size_of,
};

/// Requirements measured before rewrite execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    formats: usize,
    conditions: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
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
    pub const fn references(self) -> usize {
        self.references
    }

    #[must_use]
    pub const fn formats(self) -> usize {
        self.formats
    }

    #[must_use]
    pub const fn conditions(self) -> usize {
        self.conditions
    }

    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Logical output and hidden Buffa repeated-view allocations required by
    /// the prepared operation.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source plus candidate bytes retained across the operation.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Conservative temporary backing storage for hidden Buffa repeated
    /// views.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Execution ceilings checked against prepared requirements.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    formats: usize,
    conditions: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Set every execution ceiling to the measured requirements.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        Self {
            output_bytes: requirements.output_bytes,
            fields: requirements.fields,
            work_bytes: requirements.work_bytes,
            max_depth: requirements.max_depth,
            references: requirements.references,
            formats: requirements.formats,
            conditions: requirements.conditions,
            text_bytes: requirements.text_bytes,
            allocations: requirements.allocations,
            retained_bytes: requirements.retained_bytes,
            scratch_bytes: requirements.scratch_bytes,
        }
    }

    /// Set all ceilings to their largest representable values.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            references: usize::MAX,
            formats: usize::MAX,
            conditions: usize::MAX,
            text_bytes: usize::MAX,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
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
    pub const fn with_references(mut self, value: usize) -> Self {
        self.references = value;
        self
    }

    #[must_use]
    pub const fn with_formats(mut self, value: usize) -> Self {
        self.formats = value;
        self
    }

    #[must_use]
    pub const fn with_conditions(mut self, value: usize) -> Self {
        self.conditions = value;
        self
    }

    #[must_use]
    pub const fn with_text_bytes(mut self, value: usize) -> Self {
        self.text_bytes = value;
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

/// Bytes emitted by a canonical or source-preserving rewrite.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: DecodeReport,
}

impl RewriteOutput {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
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

pub(super) fn write_counts(write: CustomFormatWrite<'_, '_>) -> Result<WriteCounts, DecodeError> {
    let mut fields = format_struct_canonical_fields();
    let mut work = format_struct_canonical_len(write.default_format)?;
    let mut text = write.name.len();
    for condition in write.conditions {
        let condition = *condition;
        let nested = format_struct_canonical_len(condition.condition_format)?;
        let condition_len = condition_canonical_len(condition)?;
        fields = fields
            .checked_add(4)
            .and_then(|value| value.checked_add(format_struct_canonical_fields()))
            .ok_or_else(DecodeError::invalid)?;
        work = work
            .checked_add(condition_len)
            .and_then(|value| value.checked_add(nested))
            .ok_or_else(DecodeError::invalid)?;
        text = text
            .checked_add(condition.condition_format.custom_format_string().len())
            .ok_or_else(DecodeError::invalid)?;
    }
    fields = fields.checked_add(4).ok_or_else(DecodeError::invalid)?;
    let archive_len = custom_format_canonical_len(write)?;
    work = work
        .checked_add(archive_len)
        .ok_or_else(DecodeError::invalid)?;
    text = text
        .checked_add(write.default_format.custom_format_string().len())
        .ok_or_else(DecodeError::invalid)?;
    Ok(WriteCounts {
        fields,
        work,
        max_depth: if write.conditions.is_empty() { 1 } else { 2 },
        conditions: write.conditions.len(),
        text_bytes: text,
    })
}

/// Conservative backing-storage and logical-allocation requirements for one
/// hidden Buffa lazy repeated-bytes view.
fn repeated_view_materialization(count: usize) -> Result<(usize, usize), DecodeError> {
    if count == 0 {
        return Ok((0, 0));
    }
    let capacity = count
        .checked_next_power_of_two()
        .ok_or_else(DecodeError::invalid)?
        .max(4);
    let bytes = capacity
        .checked_mul(size_of::<&[u8]>())
        .ok_or_else(DecodeError::invalid)?;
    Ok((1, bytes))
}

/// Materialization requirements for a generated custom archive view.  Only
/// the repeated condition field owns a temporary `Vec`; singular bytes and
/// scalar fields stay borrowed or inline in the generated view.
pub(super) fn custom_format_materialization(
    condition_count: usize,
) -> Result<(usize, usize), DecodeError> {
    repeated_view_materialization(condition_count)
}

/// Materialization requirements for a generated custom registry view and all
/// generated archive views forced during its parity check.
pub(super) fn custom_format_list_materialization(
    write: CustomFormatListWrite<'_, '_>,
) -> Result<(usize, usize), DecodeError> {
    let mut allocations = 0usize;
    let mut scratch_bytes = 0usize;
    for count in [write.uuids().len(), write.custom_formats().len()] {
        let (count_allocations, count_scratch) = repeated_view_materialization(count)?;
        allocations = allocations
            .checked_add(count_allocations)
            .ok_or_else(DecodeError::invalid)?;
        scratch_bytes = scratch_bytes
            .checked_add(count_scratch)
            .ok_or_else(DecodeError::invalid)?;
    }
    for custom_format in write.custom_formats() {
        let (count_allocations, count_scratch) =
            custom_format_materialization(custom_format.conditions().len())?;
        allocations = allocations
            .checked_add(count_allocations)
            .ok_or_else(DecodeError::invalid)?;
        scratch_bytes = scratch_bytes
            .checked_add(count_scratch)
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok((allocations, scratch_bytes))
}

pub(super) fn custom_format_list_write_text_bytes(
    write: CustomFormatListWrite<'_, '_>,
) -> Result<usize, DecodeError> {
    let mut text = 0usize;
    for custom_format in write.custom_formats() {
        text = text
            .checked_add(write_counts(*custom_format)?.text_bytes)
            .ok_or_else(DecodeError::invalid)?;
    }
    Ok(text)
}

#[derive(Debug, Clone, Copy)]
pub(super) struct WriteCounts {
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
    pub(super) conditions: usize,
    pub(super) text_bytes: usize,
}

pub(super) fn rewrite_requirements(
    source: &[u8],
    source_report: DecodeReport,
    output_bytes: usize,
    formats: usize,
    conditions: usize,
    references: usize,
    text_bytes: usize,
    candidate_materialization: (usize, usize),
) -> Result<RewriteExecutionRequirements, DecodeError> {
    let candidate_work = output_bytes
        .checked_mul(2)
        .ok_or_else(DecodeError::invalid)?;
    // A source-preserving rewrite emits one field for each preflighted field;
    // scratch/work is conservatively doubled below, but the published field
    // count must describe the candidate itself for post-write verification.
    let fields = source_report.fields();
    let work_bytes = source_report
        .work_bytes()
        .checked_add(output_bytes)
        .and_then(|value| value.checked_add(candidate_work))
        .ok_or_else(DecodeError::invalid)?;
    let retained = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let allocations = source_report
        .allocations()
        .checked_add(candidate_materialization.0)
        .and_then(|value| value.checked_add(1))
        .ok_or_else(DecodeError::invalid)?;
    let scratch_bytes = source_report
        .scratch_bytes()
        .checked_add(candidate_materialization.1)
        .ok_or_else(DecodeError::invalid)?;
    Ok(RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth: source_report.max_depth(),
        references,
        formats,
        conditions,
        text_bytes,
        allocations,
        retained_bytes: retained,
        scratch_bytes,
    })
}

pub(super) fn canonical_requirements(
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    formats: usize,
    conditions: usize,
    text_bytes: usize,
    retained_bytes: usize,
    candidate_materialization: (usize, usize),
) -> Result<RewriteExecutionRequirements, DecodeError> {
    let allocations = candidate_materialization
        .0
        .checked_add(1)
        .ok_or_else(DecodeError::invalid)?;
    Ok(RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes: work_bytes
            .checked_add(output_bytes)
            .ok_or_else(DecodeError::invalid)?,
        max_depth,
        references,
        formats,
        conditions,
        text_bytes,
        allocations,
        retained_bytes,
        scratch_bytes: candidate_materialization.1,
    })
}

pub(super) fn report_from_requirements(requirements: RewriteExecutionRequirements) -> DecodeReport {
    DecodeReport {
        input_bytes: 0,
        output_bytes: requirements.output_bytes,
        fields: requirements.fields,
        work_bytes: requirements.work_bytes,
        max_depth: requirements.max_depth,
        references: requirements.references,
        formats: requirements.formats,
        conditions: requirements.conditions,
        text_bytes: requirements.text_bytes,
        allocations: requirements.allocations,
        retained_bytes: requirements.retained_bytes,
        scratch_bytes: requirements.scratch_bytes,
    }
}

pub(super) fn check_options(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    if requirements.fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if requirements.max_depth > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if requirements.references > options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: requirements.references,
            maximum: options.max_references,
        }));
    }
    if requirements.formats > options.max_items {
        return Err(DecodeError::limited(DecodeLimit::Formats {
            observed: requirements.formats,
            maximum: options.max_items,
        }));
    }
    if requirements.conditions > options.max_items {
        return Err(DecodeError::limited(DecodeLimit::Conditions {
            observed: requirements.conditions,
            maximum: options.max_items,
        }));
    }
    if requirements.text_bytes > options.max_text_bytes {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: requirements.text_bytes,
            maximum: options.max_text_bytes,
        }));
    }
    if requirements.retained_bytes
        > options
            .max_output_bytes
            .saturating_add(options.max_message_bytes)
    {
        return Err(DecodeError::limited(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: options
                .max_output_bytes
                .saturating_add(options.max_message_bytes),
        }));
    }
    Ok(())
}

pub(super) fn check_requirements(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    let checks = [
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
            DecodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: limits.work_bytes,
            },
        ),
        (
            usize::try_from(requirements.max_depth).unwrap_or(usize::MAX),
            usize::try_from(limits.max_depth).unwrap_or(usize::MAX),
            DecodeLimit::Nesting {
                observed: requirements.max_depth,
                maximum: limits.max_depth,
            },
        ),
        (
            requirements.references,
            limits.references,
            DecodeLimit::References {
                observed: requirements.references,
                maximum: limits.references,
            },
        ),
        (
            requirements.formats,
            limits.formats,
            DecodeLimit::Formats {
                observed: requirements.formats,
                maximum: limits.formats,
            },
        ),
        (
            requirements.conditions,
            limits.conditions,
            DecodeLimit::Conditions {
                observed: requirements.conditions,
                maximum: limits.conditions,
            },
        ),
        (
            requirements.text_bytes,
            limits.text_bytes,
            DecodeLimit::Text {
                observed: requirements.text_bytes,
                maximum: limits.text_bytes,
            },
        ),
        (
            requirements.allocations,
            limits.allocations,
            DecodeLimit::Allocation {
                requested: requirements.output_bytes,
            },
        ),
        (
            requirements.retained_bytes,
            limits.retained_bytes,
            DecodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: limits.retained_bytes,
            },
        ),
        (
            requirements.scratch_bytes,
            limits.scratch_bytes,
            DecodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: limits.scratch_bytes,
            },
        ),
    ];
    for (observed, maximum, error) in checks {
        if observed > maximum {
            return Err(DecodeError::limited(error));
        }
    }
    Ok(())
}
