use super::{DecodeError, DecodeLimit, DecodeOptions, MAX_CONSTRUCTED_STATES, MAX_RECURSION};
use crate::table::physical_sort;
use litchi_iwa_protos as proto;

/// Exact strict traversal accounting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) states: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl DecodeReport {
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
    pub const fn states(self) -> usize {
        self.states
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

/// Limits replayed before a prepared candidate allocates output.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) states: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    #[must_use]
    pub const fn unrestricted() -> Self {
        Self {
            output_bytes: usize::MAX,
            fields: usize::MAX,
            work_bytes: usize::MAX,
            max_depth: u32::MAX,
            states: usize::MAX,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        Self {
            output_bytes: requirements.output_bytes,
            fields: requirements.fields,
            work_bytes: requirements.work_bytes,
            max_depth: requirements.max_depth,
            states: requirements.states,
            allocations: requirements.allocations,
            retained_bytes: requirements.retained_bytes,
            scratch_bytes: requirements.scratch_bytes,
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
    pub const fn with_states(mut self, value: usize) -> Self {
        self.states = value;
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

/// Conservative prepared execution budget.
///
/// `fields` aggregates the strict source admission, raw source-preserving
/// visits, and strict candidate admissions. Repeated raw source rewalks are
/// also charged as byte work so the field and byte ceilings cover the same
/// complete call graph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) states: usize,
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
    pub const fn states(self) -> usize {
        self.states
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

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) states: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work_bytes: 0,
            max_depth: 1,
            states: 0,
            allocations: 0,
            retained_bytes: 0,
            scratch_bytes: 0,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        Ok(())
    }

    pub(super) fn work(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let bytes = bytes.checked_mul(2).ok_or_else(DecodeError::projection)?;
        self.work_bytes = self
            .work_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::projection)?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > self.options.recursion_limit || depth > MAX_RECURSION {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit.min(MAX_RECURSION),
            }));
        }
        Ok(())
    }

    pub(super) fn state(&mut self) -> Result<(), DecodeError> {
        self.states = self
            .states
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        let maximum = self.options.max_states.min(MAX_CONSTRUCTED_STATES);
        if self.states > maximum {
            return Err(DecodeError::limit(DecodeLimit::States {
                observed: self.states,
                maximum,
            }));
        }
        Ok(())
    }

    pub(super) fn allocation(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.allocations = self
            .allocations
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        if self.allocations > self.options.max_allocations {
            return Err(DecodeError::limit(DecodeLimit::Allocations {
                observed: self.allocations,
                maximum: self.options.max_allocations,
            }));
        }
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::projection)?;
        if self.scratch_bytes > self.options.max_scratch_bytes {
            return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
                observed: self.scratch_bytes,
                maximum: self.options.max_scratch_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn retain(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.retained_bytes = self
            .retained_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::projection)?;
        if self.retained_bytes > self.options.max_retained_bytes {
            return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
                observed: self.retained_bytes,
                maximum: self.options.max_retained_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn merge_dependency_report(
        &mut self,
        report: proto::numbers_table_cell_dependency_codec::DecodeReport,
    ) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(report.fields())
            .ok_or_else(DecodeError::projection)?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        self.work_bytes = self
            .work_bytes
            .checked_add(report.work_bytes())
            .ok_or_else(DecodeError::projection)?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.max_depth = self.max_depth.max(report.max_depth());
        self.states = self
            .states
            .checked_add(report.references())
            .ok_or_else(DecodeError::projection)?;
        let maximum = self.options.max_states.min(MAX_CONSTRUCTED_STATES);
        if self.states > maximum {
            return Err(DecodeError::limit(DecodeLimit::States {
                observed: self.states,
                maximum,
            }));
        }
        self.retain(report.reference_bytes())?;
        self.retain(report.text_bytes())?;
        Ok(())
    }

    pub(super) fn merge_uid_map_report(
        &mut self,
        report: physical_sort::DecodeReport,
    ) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(report.fields())
            .ok_or_else(DecodeError::projection)?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        self.work_bytes = self
            .work_bytes
            .checked_add(report.work_bytes())
            .ok_or_else(DecodeError::projection)?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.max_depth = self.max_depth.max(report.max_depth());
        self.states = self
            .states
            .checked_add(report.records())
            .and_then(|value| value.checked_add(report.elements()))
            .ok_or_else(DecodeError::projection)?;
        let maximum = self.options.max_states.min(MAX_CONSTRUCTED_STATES);
        if self.states > maximum {
            return Err(DecodeError::limit(DecodeLimit::States {
                observed: self.states,
                maximum,
            }));
        }
        Ok(())
    }

    pub(super) fn report(&self, input_bytes: usize, output_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            states: self.states,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }
}
