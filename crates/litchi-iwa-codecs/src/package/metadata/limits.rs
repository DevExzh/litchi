use buffa::DecodeOptions as BuffaDecodeOptions;
use core::fmt;

#[cfg(test)]
use super::WORK_CHARGES;
use super::{Batch, MAX_RECURSION, RewriteReport};

/// Finite aggregate policy for one decode, rewrite, and verification cycle.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    pub(super) max_components: usize,
    max_references: usize,
    pub(super) max_additions: usize,
}

impl RewriteOptions {
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_components: usize,
        max_references: usize,
        max_additions: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_components,
            max_references,
            max_additions,
        }
    }
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }
    #[must_use]
    pub const fn recursion_limit(self) -> u32 {
        self.recursion_limit
    }
    #[must_use]
    pub const fn max_components(self) -> usize {
        self.max_components
    }
    #[must_use]
    pub const fn max_references(self) -> usize {
        self.max_references
    }
    #[must_use]
    pub const fn max_additions(self) -> usize {
        self.max_additions
    }
}

/// Typed finite aggregate limit.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum RewriteLimit {
    InputBytes { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    Components { observed: usize, maximum: usize },
    References { observed: usize, maximum: usize },
    Additions { observed: usize, maximum: usize },
}

/// Content-free semantic or structural refusal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum InvalidReason {
    MalformedWire,
    LastIdentifierMismatch,
    LastIdentifierNotIncreasing,
    InvalidIdentifier,
    InvalidUuid,
    DuplicateAddition,
    ComponentMismatch,
    ExistingObjectCollision,
    ExistingUuidCollision,
    ExistingReferenceCollision,
    ConflictingWeakness,
    RemovalNotFound,
    DuplicateRemoval,
    RemovalMismatch,
    VersionedRemoval,
    CrossComponentRemoval,
    DuplicateSelector,
    VersionedComponent,
    SaveTokenMismatch,
    DuplicateSaveToken,
    SaveTokenOverflow,
    Verification,
}

/// Atomic rewrite failure. No candidate bytes escape on error.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteError {
    limit: Option<RewriteLimit>,
    reason: Option<InvalidReason>,
    allocation: Option<usize>,
}

impl RewriteError {
    #[must_use]
    pub const fn resource_limit(&self) -> Option<RewriteLimit> {
        self.limit
    }
    #[must_use]
    pub const fn invalid_reason(&self) -> Option<InvalidReason> {
        self.reason
    }
    #[must_use]
    pub const fn allocation_request(&self) -> Option<usize> {
        self.allocation
    }
}

impl fmt::Display for RewriteError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid PackageMetadata publication batch")
    }
}

impl std::error::Error for RewriteError {}

impl RewriteError {
    pub(super) const fn invalid(reason: InvalidReason) -> Self {
        Self {
            limit: None,
            reason: Some(reason),
            allocation: None,
        }
    }
    pub(super) const fn limited(limit: RewriteLimit) -> Self {
        Self {
            limit: Some(limit),
            reason: None,
            allocation: None,
        }
    }
    /// Construct a typed failure for a caller-owned visitor staging
    /// allocation. Visitors can use this when `try_reserve` refuses to grow
    /// temporary transaction state; the enclosing inspection forwards the
    /// failure without publishing a candidate.
    #[must_use]
    pub const fn allocation(requested: usize) -> Self {
        Self {
            limit: None,
            reason: None,
            allocation: Some(requested),
        }
    }
}

impl RewriteOptions {
    pub(super) fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_output_bytes.max(self.max_input_bytes))
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_output_bytes.max(self.max_input_bytes),
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

#[derive(Clone)]
pub(super) struct Budget {
    pub(super) options: RewriteOptions,
    input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    max_depth: u32,
    pub(super) components_scanned: usize,
    components_changed: usize,
    pub(super) references_scanned: usize,
    source_references_scanned: usize,
    pub(super) additions: usize,
    pub(super) removals: usize,
    allocations: usize,
    pub(super) retained_bytes: usize,
    scratch_bytes: usize,
    pub(super) source_phase: bool,
}

impl Budget {
    pub(super) fn new(
        source: &[u8],
        batch: Batch<'_>,
        options: RewriteOptions,
    ) -> Result<Self, RewriteError> {
        let mut budget = Self::new_inspection(source, options)?;
        budget.additions = batch
            .object_uuids
            .len()
            .checked_add(batch.external_references.len())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        Ok(budget)
    }

    pub(super) fn new_inspection(
        source: &[u8],
        options: RewriteOptions,
    ) -> Result<Self, RewriteError> {
        let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if options.max_input_bytes > hard || options.max_output_bytes > hard {
            return Err(RewriteError::limited(RewriteLimit::OutputBytes {
                observed: options.max_output_bytes.max(options.max_input_bytes),
                maximum: hard,
            }));
        }
        if source.len() > options.max_input_bytes {
            return Err(RewriteError::limited(RewriteLimit::InputBytes {
                observed: source.len(),
                maximum: options.max_input_bytes,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
            return Err(RewriteError::limited(RewriteLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION,
            }));
        }
        Ok(Self {
            options,
            input_bytes: source.len(),
            output_bytes: 0,
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            components_scanned: 0,
            components_changed: 0,
            references_scanned: 0,
            source_references_scanned: 0,
            additions: 0,
            removals: 0,
            allocations: 0,
            retained_bytes: 0,
            scratch_bytes: 0,
            source_phase: true,
        })
    }
    pub(super) fn preflight_repeat_from_zero(&self) -> Result<(), RewriteError> {
        self.preflight_totals(
            self.fields.checked_mul(2),
            self.work_bytes.checked_mul(2),
            self.components_scanned.checked_mul(2),
            self.references_scanned.checked_mul(2),
        )
    }
    pub(super) fn preflight_repeat_delta(&self, before: &Self) -> Result<(), RewriteError> {
        self.preflight_totals(
            self.fields.checked_add(
                self.fields
                    .checked_sub(before.fields)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
            ),
            self.work_bytes.checked_add(
                self.work_bytes
                    .checked_sub(before.work_bytes)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
            ),
            self.components_scanned.checked_add(
                self.components_scanned
                    .checked_sub(before.components_scanned)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
            ),
            self.references_scanned.checked_add(
                self.references_scanned
                    .checked_sub(before.references_scanned)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
            ),
        )
    }
    fn preflight_totals(
        &self,
        fields: Option<usize>,
        work: Option<usize>,
        components: Option<usize>,
        references: Option<usize>,
    ) -> Result<(), RewriteError> {
        let fields = fields.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if fields > self.options.max_fields {
            return Err(RewriteError::limited(RewriteLimit::Fields {
                observed: fields,
                maximum: self.options.max_fields,
            }));
        }
        let work = work.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if work > self.options.max_work_bytes {
            return Err(RewriteError::limited(RewriteLimit::Work {
                observed: work,
                maximum: self.options.max_work_bytes,
            }));
        }
        let components =
            components.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if components > self.options.max_components {
            return Err(RewriteError::limited(RewriteLimit::Components {
                observed: components,
                maximum: self.options.max_components,
            }));
        }
        let references =
            references.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if references > self.options.max_references {
            return Err(RewriteError::limited(RewriteLimit::References {
                observed: references,
                maximum: self.options.max_references,
            }));
        }
        Ok(())
    }
    pub(super) fn message(&mut self, source: &[u8], depth: u32) -> Result<(), RewriteError> {
        self.message_len(source.len(), depth)
    }
    pub(super) fn message_len(&mut self, amount: usize, depth: u32) -> Result<(), RewriteError> {
        self.depth(depth)?;
        self.work(amount)
    }
    pub(super) fn field(&mut self) -> Result<(), RewriteError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if observed > self.options.max_fields {
            return Err(RewriteError::limited(RewriteLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }
    pub(super) fn work(&mut self, amount: usize) -> Result<(), RewriteError> {
        let observed = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if observed > self.options.max_work_bytes {
            return Err(RewriteError::limited(RewriteLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        #[cfg(test)]
        WORK_CHARGES.set(WORK_CHARGES.get().saturating_add(amount));
        Ok(())
    }
    pub(super) fn depth(&mut self, depth: u32) -> Result<(), RewriteError> {
        if depth > self.options.recursion_limit {
            return Err(RewriteError::limited(RewriteLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }
    pub(super) fn component(&mut self) -> Result<(), RewriteError> {
        let observed = self
            .components_scanned
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if observed > self.options.max_components {
            return Err(RewriteError::limited(RewriteLimit::Components {
                observed,
                maximum: self.options.max_components,
            }));
        }
        self.components_scanned = observed;
        Ok(())
    }
    pub(super) fn changed_component(&mut self) -> Result<(), RewriteError> {
        self.components_changed = self
            .components_changed
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        Ok(())
    }
    pub(super) fn reference(&mut self) -> Result<(), RewriteError> {
        let observed = self
            .references_scanned
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        if observed > self.options.max_references {
            return Err(RewriteError::limited(RewriteLimit::References {
                observed,
                maximum: self.options.max_references,
            }));
        }
        self.references_scanned = observed;
        if self.source_phase {
            self.source_references_scanned = self
                .source_references_scanned
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        }
        Ok(())
    }
    pub(super) fn output_size(&self, amount: usize) -> Result<(), RewriteError> {
        if amount > self.options.max_output_bytes {
            return Err(RewriteError::limited(RewriteLimit::OutputBytes {
                observed: amount,
                maximum: self.options.max_output_bytes,
            }));
        }
        Ok(())
    }
    pub(super) fn allocation(&mut self, scratch: usize) -> Result<(), RewriteError> {
        self.allocations = self
            .allocations
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(scratch)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        Ok(())
    }
    pub(super) fn pad_repeated_counters(
        &mut self,
        fields: usize,
        work: usize,
        components: usize,
        references: usize,
    ) -> Result<(), RewriteError> {
        if self.fields > fields
            || self.components_scanned > components
            || self.references_scanned > references
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        self.fields = fields;
        self.components_scanned = components;
        self.references_scanned = references;
        if self.work_bytes > work {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        self.work(work - self.work_bytes)?;
        Ok(())
    }
    pub(super) const fn report(&self) -> RewriteReport {
        RewriteReport {
            input_bytes: self.input_bytes,
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            components_scanned: self.components_scanned,
            components_changed: self.components_changed,
            references_scanned: self.references_scanned,
            source_references_scanned: self.source_references_scanned,
            additions: self.additions,
            removals: self.removals,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }
}
