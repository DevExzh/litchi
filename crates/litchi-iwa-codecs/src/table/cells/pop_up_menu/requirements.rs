use super::{DecodeError, DecodeLimit, DecodeOptions, DecodeReport, fmt};

/// Exact preflight requirements for a prepared popup write.
///
/// The field/work/depth/item/reference values are the strict candidate-decode
/// values used by `execute` after emission; execution therefore cannot publish
/// a candidate whose wire shape diverges from the prepared projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) references: usize,
    pub(super) items: usize,
    pub(super) text_bytes: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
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
    pub const fn items(self) -> usize {
        self.items
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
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

/// Caller-provided execution ceilings for a prepared write.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    items: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from a prepared requirement set.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        Self {
            output_bytes: requirements.output_bytes,
            fields: requirements.fields,
            work_bytes: requirements.work_bytes,
            max_depth: requirements.max_depth,
            references: requirements.references,
            items: requirements.items,
            text_bytes: requirements.text_bytes,
            allocations: requirements.allocations,
            retained_bytes: requirements.retained_bytes,
            scratch_bytes: requirements.scratch_bytes,
        }
    }

    /// Start with independent outer limits set to their largest values.
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            references: usize::MAX,
            items: usize::MAX,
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
    pub const fn with_items(mut self, value: usize) -> Self {
        self.items = value;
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

/// Output of a prepared popup write. Candidates remain private to the package
/// transaction until locality and reopen checks complete.
#[derive(PartialEq, Eq)]
pub struct RewriteOutput {
    pub(super) bytes: Vec<u8>,
    pub(super) report: DecodeReport,
}

impl fmt::Debug for RewriteOutput {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("RewriteOutput")
            .field("output_bytes", &self.bytes.len())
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
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }
    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }
}

pub(super) fn report_from_requirements(requirements: RewriteExecutionRequirements) -> DecodeReport {
    DecodeReport {
        input_bytes: 0,
        output_bytes: requirements.output_bytes,
        fields: requirements.fields,
        work_bytes: requirements.work_bytes,
        max_depth: requirements.max_depth,
        references: requirements.references,
        items: requirements.items,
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
    // Candidate verification decodes the emitted bytes with the original
    // caller-owned message ceiling. Keep that ceiling authoritative rather
    // than widening it to fit the candidate after preparation; otherwise a
    // one-byte varint growth could allocate and publish a message the caller
    // explicitly refused to admit. This check runs before output allocation.
    if requirements.output_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::InputBytes {
            observed: requirements.output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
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
    if requirements.items > options.max_items {
        return Err(DecodeError::limited(DecodeLimit::Items {
            observed: requirements.items,
            maximum: options.max_items,
        }));
    }
    if requirements.text_bytes > options.max_text_bytes {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: requirements.text_bytes,
            maximum: options.max_text_bytes,
        }));
    }
    Ok(())
}

pub(super) fn check_requirements(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    macro_rules! check {
        ($observed:expr, $maximum:expr, $kind:ident) => {
            if $observed > $maximum {
                return Err(DecodeError::limited(DecodeLimit::$kind {
                    observed: $observed,
                    maximum: $maximum,
                }));
            }
        };
    }
    check!(requirements.output_bytes, limits.output_bytes, OutputBytes);
    check!(requirements.fields, limits.fields, Fields);
    check!(requirements.work_bytes, limits.work_bytes, Work);
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    check!(requirements.references, limits.references, References);
    check!(requirements.items, limits.items, Items);
    check!(requirements.text_bytes, limits.text_bytes, Text);
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limited(DecodeLimit::Allocation {
            requested: requirements.allocations,
        }));
    }
    check!(requirements.retained_bytes, limits.retained_bytes, Retained);
    check!(requirements.scratch_bytes, limits.scratch_bytes, Scratch);
    Ok(())
}
