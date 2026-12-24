#[cfg(test)]
use super::record_output_allocation;
use super::{
    AdditionSaveTokenBatch, AdditionSaveTokenScanState, Batch, Budget, CombinedSaveTokenBatch,
    InvalidReason, RawFieldBytes, RemovalSaveTokenBatch, RemovalScanState, RewriteError,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport,
    SaveTokenBatch, SaveTokenScanMode, SaveTokenScanState, ScanMode, ScanState,
    preflight_execution, rewrite_addition_save_token_into, rewrite_combined_addition_removal_into,
    rewrite_combined_into, rewrite_into, rewrite_save_token_into,
    scan_addition_save_token_metadata, scan_metadata, scan_removal_metadata,
    scan_removal_metadata_with_replacements, scan_save_token_metadata, subtract_report,
    validate_execution_report,
};

/// Output-free, semantically validated PackageMetadata rewrite.
pub struct PreparedPackageMetadataRewrite<'source, 'batch> {
    pub(super) source: &'source [u8],
    pub(super) batch: Batch<'batch>,
    pub(super) budget: Budget,
    pub(super) prepare_report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) output_size: usize,
}

impl PreparedPackageMetadataRewrite<'_, '_> {
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.prepare_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(
        mut self,
        limits: RewriteExecutionLimits,
    ) -> Result<RewriteOutput, RewriteError> {
        preflight_execution(self.requirements, limits)?;
        let before = self.budget.report();
        let mut candidate = Vec::new();
        #[cfg(test)]
        record_output_allocation();
        candidate
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        if candidate.capacity() != self.output_size {
            return Err(RewriteError::allocation(self.output_size));
        }
        self.budget.allocation(0)?;
        rewrite_into(self.source, self.batch, &mut candidate, &mut self.budget)?;
        if candidate.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }

        self.budget.source_phase = false;
        let mut verified_state = ScanState::new(self.batch, &mut self.budget)?;
        scan_metadata(
            &candidate,
            self.batch,
            ScanMode::Verification,
            &mut verified_state,
            &mut self.budget,
            false,
        )?;
        verified_state.validate_verification()?;
        self.budget.output_bytes = candidate.len();
        self.budget.retained_bytes = candidate.len();
        let report = subtract_report(self.budget.report(), before)?;
        validate_execution_report(report, self.requirements)?;
        Ok(RewriteOutput {
            bytes: candidate,
            report,
        })
    }
}

/// Output-free, semantically validated save-token rewrite.
pub struct PreparedPackageMetadataSaveTokenRewrite<'source, 'batch> {
    pub(super) source: &'source [u8],
    pub(super) batch: SaveTokenBatch<'batch>,
    pub(super) new_root: u64,
    pub(super) source_last_raw: RawFieldBytes,
    pub(super) source_last: u64,
    pub(super) budget: Budget,
    pub(super) prepare_report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) output_size: usize,
}

impl PreparedPackageMetadataSaveTokenRewrite<'_, '_> {
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.prepare_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(
        mut self,
        limits: RewriteExecutionLimits,
    ) -> Result<RewriteOutput, RewriteError> {
        preflight_execution(self.requirements, limits)?;
        let before = self.budget.report();
        let mut candidate = Vec::new();
        #[cfg(test)]
        record_output_allocation();
        candidate
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        if candidate.capacity() != self.output_size {
            return Err(RewriteError::allocation(self.output_size));
        }
        self.budget.allocation(0)?;
        rewrite_save_token_into(
            self.source,
            self.batch,
            self.new_root,
            &mut candidate,
            &mut self.budget,
        )?;
        if candidate.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }

        self.budget.source_phase = false;
        let mut candidate_state = SaveTokenScanState::new(self.batch, &mut self.budget)?;
        scan_save_token_metadata(
            &candidate,
            self.batch,
            SaveTokenScanMode::Verification,
            &mut candidate_state,
            Some((self.source_last_raw, self.source_last, self.new_root, None)),
            &mut self.budget,
        )?;
        candidate_state.validate_candidate(self.new_root)?;
        self.budget.output_bytes = candidate.len();
        self.budget.retained_bytes = candidate.len();
        let report = subtract_report(self.budget.report(), before)?;
        validate_execution_report(report, self.requirements)?;
        Ok(RewriteOutput {
            bytes: candidate,
            report,
        })
    }
}

/// Output-free, semantically validated registry-addition and save-token
/// rewrite.
pub struct PreparedPackageMetadataAdditionSaveTokenRewrite<'source, 'batch> {
    pub(super) source: &'source [u8],
    pub(super) batch: AdditionSaveTokenBatch<'batch>,
    pub(super) new_last: u64,
    pub(super) new_token: u64,
    pub(super) budget: Budget,
    pub(super) prepare_report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) output_size: usize,
    pub(super) planned_fields: usize,
    pub(super) planned_work: usize,
    pub(super) planned_components: usize,
    pub(super) planned_references: usize,
}

impl PreparedPackageMetadataAdditionSaveTokenRewrite<'_, '_> {
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.prepare_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(
        mut self,
        limits: RewriteExecutionLimits,
    ) -> Result<RewriteOutput, RewriteError> {
        preflight_execution(self.requirements, limits)?;
        let before = self.budget.report();
        let mut candidate = Vec::new();
        #[cfg(test)]
        record_output_allocation();
        candidate
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        if candidate.capacity() != self.output_size {
            return Err(RewriteError::allocation(self.output_size));
        }
        self.budget.allocation(0)?;
        rewrite_addition_save_token_into(
            self.source,
            self.batch,
            self.new_last,
            self.new_token,
            &mut candidate,
            &mut self.budget,
        )?;
        if candidate.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }

        self.budget.source_phase = false;
        let mut candidate_state = AdditionSaveTokenScanState::new(
            self.batch.additions,
            self.batch.save_tokens,
            &mut self.budget,
        )?;
        scan_addition_save_token_metadata(
            &candidate,
            self.batch,
            ScanMode::Verification,
            &mut candidate_state,
            Some((self.new_last, self.new_token)),
            &mut self.budget,
        )?;
        candidate_state.additions.validate_verification()?;
        candidate_state
            .save_tokens
            .validate_candidate(self.new_token)?;
        if candidate_state.save_tokens.last != Some(self.new_last) {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        self.budget.pad_repeated_counters(
            self.planned_fields,
            self.planned_work,
            self.planned_components,
            self.planned_references,
        )?;
        self.budget.output_bytes = candidate.len();
        self.budget.retained_bytes = candidate.len();
        let report = subtract_report(self.budget.report(), before)?;
        validate_execution_report(report, self.requirements)?;
        Ok(RewriteOutput {
            bytes: candidate,
            report,
        })
    }
}

/// Output-free, semantically validated registry-removal and save-token
/// rewrite.
pub struct PreparedPackageMetadataRemovalSaveTokenRewrite<'source, 'batch> {
    pub(super) source: &'source [u8],
    pub(super) batch: RemovalSaveTokenBatch<'batch>,
    pub(super) new_root: u64,
    pub(super) source_last_raw: RawFieldBytes,
    pub(super) source_last: u64,
    pub(super) budget: Budget,
    pub(super) prepare_report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) output_size: usize,
    pub(super) planned_fields: usize,
    pub(super) planned_work: usize,
    pub(super) planned_components: usize,
    pub(super) planned_references: usize,
}

impl PreparedPackageMetadataRemovalSaveTokenRewrite<'_, '_> {
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.prepare_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(
        mut self,
        limits: RewriteExecutionLimits,
    ) -> Result<RewriteOutput, RewriteError> {
        preflight_execution(self.requirements, limits)?;
        let before = self.budget.report();
        let mut candidate = Vec::new();
        #[cfg(test)]
        record_output_allocation();
        candidate
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        if candidate.capacity() != self.output_size {
            return Err(RewriteError::allocation(self.output_size));
        }
        self.budget.allocation(0)?;
        rewrite_combined_into(
            self.source,
            self.batch,
            self.new_root,
            &mut candidate,
            &mut self.budget,
        )?;
        if candidate.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }

        self.budget.source_phase = false;
        let candidate_removals = self.batch.removals.with_expected_last_object_identifier(
            self.batch.removals.output_last_object_identifier(),
        );
        let mut verified_removals = RemovalScanState::new(candidate_removals, &mut self.budget)?;
        scan_removal_metadata(
            &candidate,
            candidate_removals,
            &mut verified_removals,
            &mut self.budget,
            true,
        )?;
        verified_removals.validate_candidate()?;

        let mut verified_tokens =
            SaveTokenScanState::new(self.batch.save_tokens, &mut self.budget)?;
        scan_save_token_metadata(
            &candidate,
            self.batch.save_tokens,
            SaveTokenScanMode::Verification,
            &mut verified_tokens,
            Some((
                self.source_last_raw,
                self.source_last,
                self.new_root,
                self.batch.removals.new_last_object_identifier,
            )),
            &mut self.budget,
        )?;
        verified_tokens.validate_candidate(self.new_root)?;
        self.budget.pad_repeated_counters(
            self.planned_fields,
            self.planned_work,
            self.planned_components,
            self.planned_references,
        )?;
        self.budget.output_bytes = candidate.len();
        self.budget.retained_bytes = candidate.len();
        let report = subtract_report(self.budget.report(), before)?;
        validate_execution_report(report, self.requirements)?;
        Ok(RewriteOutput {
            bytes: candidate,
            report,
        })
    }
}

/// Output-free, semantically validated combined registry transition and
/// save-token rewrite.
pub struct PreparedPackageMetadataCombinedSaveTokenRewrite<'source, 'batch> {
    pub(super) source: &'source [u8],
    pub(super) batch: CombinedSaveTokenBatch<'batch>,
    pub(super) new_token: u64,
    pub(super) budget: Budget,
    pub(super) prepare_report: RewriteReport,
    pub(super) requirements: RewriteExecutionRequirements,
    pub(super) output_size: usize,
    pub(super) planned_fields: usize,
    pub(super) planned_work: usize,
    pub(super) planned_components: usize,
    pub(super) planned_references: usize,
}

impl PreparedPackageMetadataCombinedSaveTokenRewrite<'_, '_> {
    #[must_use]
    pub const fn prepare_report(&self) -> RewriteReport {
        self.prepare_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(
        mut self,
        limits: RewriteExecutionLimits,
    ) -> Result<RewriteOutput, RewriteError> {
        preflight_execution(self.requirements, limits)?;
        let before = self.budget.report();
        let mut candidate = Vec::new();
        #[cfg(test)]
        record_output_allocation();
        candidate
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        if candidate.capacity() != self.output_size {
            return Err(RewriteError::allocation(self.output_size));
        }
        self.budget.allocation(0)?;
        rewrite_combined_addition_removal_into(
            self.source,
            self.batch,
            self.new_token,
            &mut candidate,
            &mut self.budget,
        )?;
        if candidate.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }

        self.budget.source_phase = false;
        let additions = AdditionSaveTokenBatch::new(self.batch.additions(), self.batch.save_tokens);
        let mut verified_additions = AdditionSaveTokenScanState::new(
            self.batch.additions(),
            self.batch.save_tokens,
            &mut self.budget,
        )?;
        scan_addition_save_token_metadata(
            &candidate,
            additions,
            ScanMode::Verification,
            &mut verified_additions,
            Some((
                self.batch.transition.new_last_object_identifier,
                self.new_token,
            )),
            &mut self.budget,
        )?;
        verified_additions.additions.validate_verification()?;
        verified_additions
            .save_tokens
            .validate_candidate(self.new_token)?;

        // The candidate has already advanced the root last-object watermark.
        // Removal verification still checks the removal records, but its
        // expected root must match the post-transition candidate rather than
        // the source snapshot used during preparation.
        let candidate_removals = self
            .batch
            .transition
            .removals_with_expected_last(self.batch.transition.new_last_object_identifier);
        let mut verified_removals = RemovalScanState::new(candidate_removals, &mut self.budget)?;
        scan_removal_metadata_with_replacements(
            &candidate,
            candidate_removals,
            &mut verified_removals,
            &mut self.budget,
            true,
            self.batch.transition.additions_external_references,
        )?;
        verified_removals.validate_candidate()?;
        self.budget.pad_repeated_counters(
            self.planned_fields,
            self.planned_work,
            self.planned_components,
            self.planned_references,
        )?;
        self.budget.output_bytes = candidate.len();
        self.budget.retained_bytes = candidate.len();
        let report = subtract_report(self.budget.report(), before)?;
        validate_execution_report(report, self.requirements)?;
        Ok(RewriteOutput {
            bytes: candidate,
            report,
        })
    }
}
