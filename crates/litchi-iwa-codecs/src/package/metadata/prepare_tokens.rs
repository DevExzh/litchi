use super::{
    AdditionSaveTokenBatch, AdditionSaveTokenScanState, Budget, CombinedSaveTokenBatch,
    InvalidReason, PreparedPackageMetadataAdditionSaveTokenRewrite,
    PreparedPackageMetadataCombinedSaveTokenRewrite,
    PreparedPackageMetadataRemovalSaveTokenRewrite, PreparedPackageMetadataSaveTokenRewrite,
    RemovalSaveTokenBatch, RemovalScanState, RewriteError, RewriteLimit, RewriteOptions,
    RewriteOutput, RewriteReport, SaveTokenBatch, SaveTokenScanMode, SaveTokenScanState, ScanMode,
    add_reports, addition_save_token_execution_requirements, addition_save_token_output_size,
    charge_combined_addition_removal_candidate, charge_combined_addition_removal_rewrite,
    charge_combined_candidate_verification, charge_combined_rewrite,
    combined_addition_removal_output_size, combined_output_size,
    combined_save_token_execution_requirements,
    precharge_addition_save_token_rewrite_and_verification,
    precharge_save_token_rewrite_and_verification, removal_save_token_execution_requirements,
    repeated_counter, save_token_execution_requirements, save_token_output_size,
    scan_addition_save_token_metadata, scan_combined_addition_save_token_metadata,
    scan_removal_metadata, scan_save_token_metadata, selector_count, subtract_report,
    validate_addition_save_token_selector_coverage, validate_batch, validate_batch_duplicates,
    validate_combined_batch, validate_combined_batch_duplicates,
    validate_combined_selector_coverage, validate_combined_transition_selector_coverage,
    validate_removal_batch, validate_removal_batch_duplicates, validate_save_token_batch,
    validate_save_token_selector_duplicates,
};

/// Rewrite the package root save token and the selected current component
/// save tokens in one raw-preserving atomic candidate.
pub fn prepare_package_metadata_save_tokens<'source, 'batch>(
    source: &'source [u8],
    batch: SaveTokenBatch<'batch>,
    options: RewriteOptions,
) -> Result<PreparedPackageMetadataSaveTokenRewrite<'source, 'batch>, RewriteError> {
    validate_save_token_batch(batch, options)?;
    let mut budget = Budget::new_inspection(source, options)?;
    validate_save_token_selector_duplicates(batch, &mut budget)?;
    let mut source_state = SaveTokenScanState::new(batch, &mut budget)?;
    scan_save_token_metadata(
        source,
        batch,
        SaveTokenScanMode::Source,
        &mut source_state,
        None,
        &mut budget,
    )?;
    let old_root = source_state.validate_source()?;
    let source_last_raw = source_state
        .last_raw
        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
    let source_last = source_state
        .last
        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
    let new_root = old_root
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::SaveTokenOverflow))?;

    let output_size = save_token_output_size(source, batch, new_root, &mut budget)?;
    budget.output_size(output_size)?;
    let before_execution = budget.clone();
    precharge_save_token_rewrite_and_verification(
        source,
        batch,
        new_root,
        output_size,
        &mut budget,
    )?;
    budget.preflight_repeat_delta(&before_execution)?;
    let predicted = subtract_report(budget.report(), before_execution.report())?;
    let requirements = save_token_execution_requirements(batch, output_size, predicted)?;
    let prepare_report = budget.report();
    Ok(PreparedPackageMetadataSaveTokenRewrite {
        source,
        batch,
        new_root,
        source_last_raw,
        source_last,
        budget,
        prepare_report,
        requirements,
        output_size,
    })
}

pub fn rewrite_package_metadata_save_tokens(
    source: &[u8],
    batch: SaveTokenBatch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_save_tokens(source, batch, options)?;
    let prepare_report = prepared.prepare_report();
    let limits = prepared.execution_requirements().exact_limits();
    let mut output = prepared.execute(limits)?;
    output.report = add_reports(prepare_report, output.report())?;
    Ok(output)
}

/// Atomically append registry records, advance the root object watermark, and
/// advance the selected current-component save tokens.
///
/// This is the addition counterpart to
/// [`rewrite_package_metadata_removals_and_save_tokens`].  The source is
/// scanned once for both transitions, one exact output size is computed, and
/// one candidate is reserved and verified before it is returned.  All
/// unselected and versioned metadata remains source-authoritative.
pub fn prepare_package_metadata_additions_and_save_tokens<'source, 'batch>(
    source: &'source [u8],
    batch: AdditionSaveTokenBatch<'batch>,
    options: RewriteOptions,
) -> Result<PreparedPackageMetadataAdditionSaveTokenRewrite<'source, 'batch>, RewriteError> {
    validate_batch(batch.additions, options)?;
    validate_save_token_batch(batch.save_tokens, options)?;
    let selector_count = selector_count(batch.additions);
    if selector_count > options.max_components {
        return Err(RewriteError::limited(RewriteLimit::Components {
            observed: selector_count,
            maximum: options.max_components,
        }));
    }

    let mut budget = Budget::new(source, batch.additions, options)?;
    budget.additions = batch
        .additions
        .object_uuids
        .len()
        .checked_add(batch.additions.external_references.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    validate_batch_duplicates(batch.additions, &mut budget)?;
    validate_save_token_selector_duplicates(batch.save_tokens, &mut budget)?;
    validate_addition_save_token_selector_coverage(batch, &mut budget)?;

    let mut source_state =
        AdditionSaveTokenScanState::new(batch.additions, batch.save_tokens, &mut budget)?;
    scan_addition_save_token_metadata(
        source,
        batch,
        ScanMode::Source,
        &mut source_state,
        None,
        &mut budget,
    )?;
    source_state.additions.validate_selectors()?;
    let old_root = source_state.save_tokens.validate_source()?;
    if source_state
        .save_tokens
        .last
        .is_none_or(|value| value != batch.additions.expected_last_object_identifier)
    {
        return Err(RewriteError::invalid(InvalidReason::LastIdentifierMismatch));
    }
    let new_last = batch.additions.new_last_object_identifier;
    let new_token = old_root
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::SaveTokenOverflow))?;

    let output_size =
        addition_save_token_output_size(source, batch, new_last, new_token, &mut budget)?;
    budget.output_size(output_size)?;
    let before_execution = budget.clone();
    precharge_addition_save_token_rewrite_and_verification(
        source,
        batch,
        new_token,
        output_size,
        &mut budget,
    )?;
    budget.preflight_repeat_delta(&before_execution)?;
    let planned_fields = repeated_counter(before_execution.fields, budget.fields)?
        .checked_add(before_execution.fields)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let planned_work = repeated_counter(before_execution.work_bytes, budget.work_bytes)?
        .checked_add(before_execution.work_bytes)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let planned_components = repeated_counter(
        before_execution.components_scanned,
        budget.components_scanned,
    )?
    .checked_add(before_execution.components_scanned)
    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let planned_references = repeated_counter(
        before_execution.references_scanned,
        budget.references_scanned,
    )?
    .checked_add(before_execution.references_scanned)
    .and_then(|value| {
        value.checked_add(
            batch
                .additions
                .object_uuids
                .len()
                .checked_add(batch.additions.external_references.len())?,
        )
    })
    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let prepare_report = budget.report();
    let execution = RewriteReport {
        input_bytes: 0,
        output_bytes: 0,
        fields: planned_fields
            .checked_sub(prepare_report.fields())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        work_bytes: planned_work
            .checked_sub(prepare_report.work_bytes())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        max_depth: prepare_report.max_depth(),
        components_scanned: planned_components
            .checked_sub(prepare_report.components_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        components_changed: 0,
        references_scanned: planned_references
            .checked_sub(prepare_report.references_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        source_references_scanned: 0,
        additions: 0,
        removals: 0,
        allocations: 0,
        retained_bytes: 0,
        scratch_bytes: 0,
    };
    let requirements = addition_save_token_execution_requirements(batch, output_size, execution)?;
    Ok(PreparedPackageMetadataAdditionSaveTokenRewrite {
        source,
        batch,
        new_last,
        new_token,
        budget,
        prepare_report,
        requirements,
        output_size,
        planned_fields,
        planned_work,
        planned_components,
        planned_references,
    })
}

pub fn rewrite_package_metadata_additions_and_save_tokens(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_additions_and_save_tokens(source, batch, options)?;
    let prepare_report = prepared.prepare_report();
    let limits = prepared.execution_requirements().exact_limits();
    let mut output = prepared.execute(limits)?;
    output.report = add_reports(prepare_report, output.report())?;
    Ok(output)
}

/// Atomically remove exact registry ownership records, optionally lower the
/// root watermark, and advance selected current-component save tokens.
///
/// The source is scanned for both transitions before the sole output buffer
/// is reserved.  Field 1 remains raw unless a strict lower watermark was
/// requested; every unselected/versioned record remains raw;
/// the only other scalar replacements are root field 8 and selected
/// current-component field 12.  A removal that would cross a versioned or
/// ambiguous owner is rejected by the same strict ownership scanner used by
/// [`remove_package_metadata`](super::remove_package_metadata).
pub fn prepare_package_metadata_removals_and_save_tokens<'source, 'batch>(
    source: &'source [u8],
    batch: RemovalSaveTokenBatch<'batch>,
    options: RewriteOptions,
) -> Result<PreparedPackageMetadataRemovalSaveTokenRewrite<'source, 'batch>, RewriteError> {
    validate_removal_batch(batch.removals, options)?;
    validate_save_token_batch(batch.save_tokens, options)?;

    let mut budget = Budget::new_inspection(source, options)?;
    budget.removals = batch
        .removals
        .object_uuids
        .len()
        .checked_add(batch.removals.external_references.len())
        .and_then(|count| count.checked_add(batch.removals.data_reference_owners.len()))
        .and_then(|count| {
            count.checked_add(usize::from(batch.removals.data_metadata_map.is_some()))
        })
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    validate_removal_batch_duplicates(batch.removals, &mut budget)?;
    validate_save_token_selector_duplicates(batch.save_tokens, &mut budget)?;
    validate_combined_selector_coverage(batch.removals, batch.save_tokens, &mut budget)?;

    let mut removal_state = RemovalScanState::new(batch.removals, &mut budget)?;
    scan_removal_metadata(
        source,
        batch.removals,
        &mut removal_state,
        &mut budget,
        false,
    )?;
    removal_state.validate_source()?;

    let mut save_state = SaveTokenScanState::new(batch.save_tokens, &mut budget)?;
    scan_save_token_metadata(
        source,
        batch.save_tokens,
        SaveTokenScanMode::Source,
        &mut save_state,
        None,
        &mut budget,
    )?;
    let old_root = save_state.validate_source()?;
    if old_root == u64::MAX
        || save_state.last != Some(batch.removals.expected_last_object_identifier)
    {
        return Err(RewriteError::invalid(if old_root == u64::MAX {
            InvalidReason::SaveTokenOverflow
        } else {
            InvalidReason::LastIdentifierMismatch
        }));
    }
    let new_root = old_root
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::SaveTokenOverflow))?;

    let output_size = combined_output_size(source, batch, new_root, &mut budget)?;
    budget.output_size(output_size)?;

    // Charge the complete rewrite and a conservative candidate verification
    // before reserving the sole output buffer.  Candidate scans use the
    // source shape as an upper bound (removals only shrink it); inserted token
    // fields and the output-size delta are charged explicitly.
    let measured = budget.clone();
    budget.source_phase = false;
    charge_combined_rewrite(source, batch, new_root, &mut budget)?;
    charge_combined_candidate_verification(source, batch, new_root, output_size, &mut budget)?;
    budget.preflight_repeat_delta(&measured)?;
    let planned_fields = repeated_counter(measured.fields, budget.fields)?;
    let planned_work = repeated_counter(measured.work_bytes, budget.work_bytes)?;
    let planned_components =
        repeated_counter(measured.components_scanned, budget.components_scanned)?;
    let planned_references =
        repeated_counter(measured.references_scanned, budget.references_scanned)?;

    let source_last_raw = save_state
        .last_raw
        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
    let source_last = save_state
        .last
        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
    let prepare_report = budget.report();
    let execution = RewriteReport {
        input_bytes: 0,
        output_bytes: 0,
        fields: planned_fields
            .checked_sub(prepare_report.fields())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        work_bytes: planned_work
            .checked_sub(prepare_report.work_bytes())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        max_depth: prepare_report.max_depth(),
        components_scanned: planned_components
            .checked_sub(prepare_report.components_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        components_changed: 0,
        references_scanned: planned_references
            .checked_sub(prepare_report.references_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        source_references_scanned: 0,
        additions: 0,
        removals: 0,
        allocations: 0,
        retained_bytes: 0,
        scratch_bytes: 0,
    };
    let requirements = removal_save_token_execution_requirements(batch, output_size, execution)?;
    Ok(PreparedPackageMetadataRemovalSaveTokenRewrite {
        source,
        batch,
        new_root,
        source_last_raw,
        source_last,
        budget,
        prepare_report,
        requirements,
        output_size,
        planned_fields,
        planned_work,
        planned_components,
        planned_references,
    })
}

pub fn rewrite_package_metadata_removals_and_save_tokens(
    source: &[u8],
    batch: RemovalSaveTokenBatch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_removals_and_save_tokens(source, batch, options)?;
    let prepare_report = prepared.prepare_report();
    let limits = prepared.execution_requirements().exact_limits();
    let mut output = prepared.execute(limits)?;
    output.report = add_reports(prepare_report, output.report())?;
    Ok(output)
}

/// Atomically apply registry additions and removals, advance the root object
/// watermark, and advance each distinct touched current-component token once.
///
/// The source is scanned for both sides before the single candidate buffer is
/// reserved.  This is the only supported way to express an ownership edge
/// transition (for example, removing an old weak edge and adding its exact
/// strong replacement); executing the existing addition and removal APIs
/// separately is intentionally not equivalent.
pub fn prepare_package_metadata_combined_additions_and_removals_and_save_tokens<'source, 'batch>(
    source: &'source [u8],
    batch: CombinedSaveTokenBatch<'batch>,
    options: RewriteOptions,
) -> Result<PreparedPackageMetadataCombinedSaveTokenRewrite<'source, 'batch>, RewriteError> {
    validate_combined_batch(batch.transition, options)?;
    validate_save_token_batch(batch.save_tokens, options)?;

    let mut budget = Budget::new_inspection(source, options)?;
    budget.additions = batch
        .transition
        .additions_object_uuids
        .len()
        .checked_add(batch.transition.additions_external_references.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    budget.removals = batch
        .transition
        .removals_object_uuids
        .len()
        .checked_add(batch.transition.removals_external_references.len())
        .and_then(|value| value.checked_add(batch.transition.removals_data_reference_owners.len()))
        .and_then(|value| {
            value.checked_add(usize::from(
                batch.transition.removal_data_metadata_map.is_some(),
            ))
        })
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    validate_combined_batch_duplicates(batch.transition, &mut budget)?;
    validate_save_token_selector_duplicates(batch.save_tokens, &mut budget)?;
    validate_combined_transition_selector_coverage(
        batch.transition,
        batch.save_tokens,
        &mut budget,
    )?;

    let mut removal_state = RemovalScanState::new(batch.removals(), &mut budget)?;
    scan_removal_metadata(
        source,
        batch.removals(),
        &mut removal_state,
        &mut budget,
        false,
    )?;
    removal_state.validate_source()?;

    let additions = AdditionSaveTokenBatch::new(batch.additions(), batch.save_tokens);
    let mut addition_state =
        AdditionSaveTokenScanState::new(batch.additions(), batch.save_tokens, &mut budget)?;
    scan_combined_addition_save_token_metadata(
        source,
        additions,
        batch.removals(),
        ScanMode::Source,
        &mut addition_state,
        None,
        &mut budget,
    )?;
    addition_state.additions.validate_selectors()?;

    let mut save_state = SaveTokenScanState::new(batch.save_tokens, &mut budget)?;
    scan_save_token_metadata(
        source,
        batch.save_tokens,
        SaveTokenScanMode::Source,
        &mut save_state,
        None,
        &mut budget,
    )?;
    let old_root = save_state.validate_source()?;
    if old_root == u64::MAX
        || save_state.last != Some(batch.transition.expected_last_object_identifier)
    {
        return Err(RewriteError::invalid(if old_root == u64::MAX {
            InvalidReason::SaveTokenOverflow
        } else {
            InvalidReason::LastIdentifierMismatch
        }));
    }
    let new_token = old_root
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::SaveTokenOverflow))?;

    let output_size = combined_addition_removal_output_size(source, batch, new_token, &mut budget)?;
    budget.output_size(output_size)?;

    let measured = budget.clone();
    charge_combined_addition_removal_rewrite(source, batch, new_token, &mut budget)?;
    budget.source_phase = false;
    charge_combined_addition_removal_candidate(source, batch, output_size, new_token, &mut budget)?;
    let planned_fields = repeated_counter(measured.fields, budget.fields)?;
    let planned_work = repeated_counter(measured.work_bytes, budget.work_bytes)?;
    let planned_components =
        repeated_counter(measured.components_scanned, budget.components_scanned)?;
    let planned_references =
        repeated_counter(measured.references_scanned, budget.references_scanned)?;
    budget.preflight_repeat_delta(&measured)?;

    let prepare_report = budget.report();
    let execution = RewriteReport {
        input_bytes: 0,
        output_bytes: 0,
        fields: planned_fields
            .checked_sub(prepare_report.fields())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        work_bytes: planned_work
            .checked_sub(prepare_report.work_bytes())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        max_depth: prepare_report.max_depth(),
        components_scanned: planned_components
            .checked_sub(prepare_report.components_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        components_changed: 0,
        references_scanned: planned_references
            .checked_sub(prepare_report.references_scanned())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?,
        source_references_scanned: 0,
        additions: 0,
        removals: 0,
        allocations: 0,
        retained_bytes: 0,
        scratch_bytes: 0,
    };
    let requirements = combined_save_token_execution_requirements(batch, output_size, execution)?;
    Ok(PreparedPackageMetadataCombinedSaveTokenRewrite {
        source,
        batch,
        new_token,
        budget,
        prepare_report,
        requirements,
        output_size,
        planned_fields,
        planned_work,
        planned_components,
        planned_references,
    })
}

/// Execute a prepared combined registry transition with its exact resource
/// requirements.
pub fn rewrite_package_metadata_combined_additions_and_removals_and_save_tokens(
    source: &[u8],
    batch: CombinedSaveTokenBatch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_combined_additions_and_removals_and_save_tokens(
        source, batch, options,
    )?;
    let prepare_report = prepared.prepare_report();
    let limits = prepared.execution_requirements().exact_limits();
    let mut output = prepared.execute(limits)?;
    output.report = add_reports(prepare_report, output.report())?;
    Ok(output)
}
