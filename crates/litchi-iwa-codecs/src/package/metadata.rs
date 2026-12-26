//! Strict raw-preserving PackageMetadata sparse-publication codec.
//!
//! Caller-owned source bytes remain authoritative. The codec performs a
//! canonical handwritten preflight, uses private Buffa lazy views only as
//! borrowed parity oracles, constructs one fallibly allocated candidate, and
//! strictly re-decodes that candidate before any bytes escape.

mod component_removal;

pub use component_removal::{
    ComponentRemovalBatch, PreparedPackageMetadataComponentRemovalRewrite,
    prepare_package_metadata_component_removals, rewrite_package_metadata_component_removal,
    rewrite_package_metadata_component_removals,
};

use core::mem::size_of;

mod limits;
use limits::Budget;
pub use limits::{InvalidReason, RewriteError, RewriteLimit, RewriteOptions};

mod batches;
pub use batches::{
    AdditionSaveTokenBatch, Batch, CombinedBatch, CombinedSaveTokenBatch, ComponentSelector,
    DataMetadataMapRemoval, DataReferenceOwnerRemoval, ExternalReferenceAddition,
    ExternalReferenceRemoval, ObjectUuidAddition, ObjectUuidRemoval, RemovalBatch,
    RemovalSaveTokenBatch, RootDataMetadataMapRemoval, SaveTokenBatch, UuidBits,
};

mod execution;
pub use execution::{
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport,
};
use execution::{
    add_reports, addition_save_token_execution_requirements,
    combined_save_token_execution_requirements, preflight_execution,
    removal_save_token_execution_requirements, save_token_execution_requirements,
    scan_state_allocations, scan_state_scratch_bytes, subtract_report, validate_execution_report,
};

mod prepared;
pub use prepared::{
    PreparedPackageMetadataAdditionSaveTokenRewrite,
    PreparedPackageMetadataCombinedSaveTokenRewrite,
    PreparedPackageMetadataRemovalSaveTokenRewrite, PreparedPackageMetadataRewrite,
    PreparedPackageMetadataSaveTokenRewrite,
};

mod inspection;
pub use inspection::{
    ComponentDescriptor, DataReferenceDescriptor, DataReferenceOwnerDescriptor,
    ExternalReferenceDescriptor, ObjectUuidDescriptor, PackageMetadataInspection,
    PackageMetadataVisitor, inspect_package_metadata_requirements,
    inspect_package_metadata_with_visitor,
};

mod additions;
use additions::{
    ScanState, SelectorCount, append_external, append_object_uuid, component_append_len,
    exact_output_size, precharge_external, precharge_object_uuid,
    precharge_rewrite_and_verification, raw_component_header, rewrite_into,
    scan_external_collision, scan_metadata, scan_object_collision, selector_at, selector_count,
    validate_batch, validate_batch_duplicates, validate_selector,
};

mod save_tokens;
use save_tokens::{
    RawFieldBytes, SaveTokenMatch, SaveTokenScanMode, SaveTokenScanState,
    precharge_save_token_rewrite_and_verification, rewrite_save_token_into, save_token_output_size,
    scan_save_token_metadata, validate_save_token_batch, validate_save_token_selector_duplicates,
};

mod addition_tokens;
use addition_tokens::{
    AdditionSaveTokenScanState, addition_save_token_output_size,
    precharge_addition_save_token_rewrite_and_verification, rewrite_addition_save_token_into,
    scan_addition_save_token_metadata, validate_addition_save_token_selector_coverage,
};

mod prepare_tokens;
pub use prepare_tokens::{
    prepare_package_metadata_additions_and_save_tokens,
    prepare_package_metadata_combined_additions_and_removals_and_save_tokens,
    prepare_package_metadata_removals_and_save_tokens, prepare_package_metadata_save_tokens,
    rewrite_package_metadata_additions_and_save_tokens,
    rewrite_package_metadata_combined_additions_and_removals_and_save_tokens,
    rewrite_package_metadata_removals_and_save_tokens, rewrite_package_metadata_save_tokens,
};

mod combined_validation;
use combined_validation::{
    validate_combined_batch, validate_combined_batch_duplicates,
    validate_combined_selector_coverage, validate_combined_transition_selector_coverage,
};

mod combined_additions;
use combined_additions::{
    charge_combined_addition_removal_candidate, charge_combined_addition_removal_rewrite,
    combined_addition_removal_output_size, rewrite_combined_addition_removal_into,
    scan_combined_addition_save_token_metadata,
};

mod removal_tokens;
use removal_tokens::{
    charge_combined_candidate_verification, charge_combined_component_rewrite,
    charge_combined_rewrite, combined_component_size, combined_output_size, component_selector,
    rewrite_combined_component_payload, rewrite_combined_into,
};

mod removals;
use removals::{
    RemovalMatchCount, RemovalScanState, removal_contains_data_identifier, removal_contains_object,
    removal_selector_at, removal_selector_count, removed_uuid_contains_object,
    validate_removal_batch, validate_removal_batch_duplicates,
};

mod removal_scan;
use removal_scan::{
    decode_root_data_metadata_map, root_data_metadata_map_selected, scan_removal_metadata,
    scan_removal_metadata_with_replacements,
};

mod references;
use references::{
    ExternalReference, ObjectUuid, component_header, decode_data_owner, decode_external_reference,
    decode_object_uuid,
};

mod removal_rewrite;
use removal_rewrite::{
    charge_removal_rewrite, data_reference_rewrite, external_field_selected, object_field_selected,
    removal_output_size, rewrite_data_reference_field, rewrite_removals_into,
};

mod wire;
use wire::{
    Field, canonical_bool, checked_add, checked_append, checked_put_key, checked_put_varint,
    checked_put_varint_field, length_delimited_field_len, next_field, put_key, put_varint,
    put_varint_field, repeated_counter, set_once, strict_utf8, take_varint, varint_field_len,
};

const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;

#[cfg(test)]
std::thread_local! {
    static OUTPUT_ALLOCATIONS: core::cell::Cell<usize> = const { core::cell::Cell::new(0) };
    static WORK_CHARGES: core::cell::Cell<usize> = const { core::cell::Cell::new(0) };
}

#[cfg(test)]
fn record_output_allocation() {
    OUTPUT_ALLOCATIONS.set(OUTPUT_ALLOCATIONS.get() + 1);
}

#[cfg(test)]
fn output_allocations() -> usize {
    OUTPUT_ALLOCATIONS.get()
}

#[cfg(test)]
fn reset_work_charges() {
    WORK_CHARGES.set(0);
}

#[cfg(test)]
fn work_charges() -> usize {
    WORK_CHARGES.get()
}

#[derive(Clone, Copy)]
enum ScanMode {
    Source,
    Verification,
}

fn zeroed_vec<T: Default + Clone>(
    amount: usize,
    budget: &mut Budget,
) -> Result<Vec<T>, RewriteError> {
    let mut output = Vec::new();
    if amount != 0 {
        output
            .try_reserve_exact(amount)
            .map_err(|_error| RewriteError::allocation(amount))?;
        if size_of::<T>() != 0 && output.capacity() != amount {
            return Err(RewriteError::allocation(amount));
        }
        budget.allocation(
            amount
                .checked_mul(size_of::<T>())
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
        output.resize(amount, T::default());
    }
    Ok(output)
}

/// Strictly rewrite one PackageMetadata payload and verify the complete result.
pub fn rewrite_package_metadata(
    source: &[u8],
    batch: Batch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_rewrite(source, batch, options)?;
    let prepare_report = prepared.prepare_report();
    let limits = prepared.execution_requirements().exact_limits();
    let mut output = prepared.execute(limits)?;
    output.report = add_reports(prepare_report, output.report)?;
    Ok(output)
}

/// Validate and size one rewrite without allocating candidate output.
pub fn prepare_package_metadata_rewrite<'source, 'batch>(
    source: &'source [u8],
    batch: Batch<'batch>,
    options: RewriteOptions,
) -> Result<PreparedPackageMetadataRewrite<'source, 'batch>, RewriteError> {
    validate_batch(batch, options)?;
    let mut budget = Budget::new(source, batch, options)?;
    validate_batch_duplicates(batch, &mut budget)?;

    let mut source_state = ScanState::new(batch, &mut budget)?;
    scan_metadata(
        source,
        batch,
        ScanMode::Source,
        &mut source_state,
        &mut budget,
        true,
    )?;
    source_state.validate_selectors()?;
    drop(source_state);

    let output_size = exact_output_size(source, batch, &mut budget)?;
    budget.output_size(output_size)?;
    let before_execution = budget.report();
    precharge_rewrite_and_verification(source, batch, output_size, &mut budget)?;
    let predicted = subtract_report(budget.report(), before_execution)?;
    let verification_scratch = scan_state_scratch_bytes(batch)?;
    let verification_allocations = scan_state_allocations(batch)?;
    let requirements = RewriteExecutionRequirements {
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
    };
    let prepare_report = budget.report();
    Ok(PreparedPackageMetadataRewrite {
        source,
        batch,
        budget,
        prepare_report,
        requirements,
        output_size,
    })
}

/// Strictly remove exact current registry records and optionally lower the
/// root last-object watermark in the same candidate.
pub fn remove_package_metadata(
    source: &[u8],
    batch: RemovalBatch<'_>,
    options: RewriteOptions,
) -> Result<RewriteOutput, RewriteError> {
    validate_removal_batch(batch, options)?;
    let mut budget = Budget::new_inspection(source, options)?;
    budget.removals = batch
        .object_uuids
        .len()
        .checked_add(batch.external_references.len())
        .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
        .and_then(|count| count.checked_add(usize::from(batch.data_metadata_map.is_some())))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    validate_removal_batch_duplicates(batch, &mut budget)?;

    let mut source_state = RemovalScanState::new(batch, &mut budget)?;
    scan_removal_metadata(source, batch, &mut source_state, &mut budget, false)?;
    source_state.validate_source()?;

    let output_size = removal_output_size(source, batch, &mut budget)?;
    budget.output_size(output_size)?;

    // Charge the rewrite and candidate-verification traversals before
    // constructing the sole owned candidate.  The source shape is a
    // conservative verification bound because removals can only shrink the
    // candidate; counters are padded after the real candidate scan so the
    // returned report remains exactly replayable at its limits.
    let measured = budget.clone();
    charge_removal_rewrite(source, batch, &mut budget)?;
    budget.source_phase = false;
    let mut candidate_shape = RemovalScanState::new(batch, &mut budget)?;
    scan_removal_metadata(source, batch, &mut candidate_shape, &mut budget, false)?;
    let planned_fields = repeated_counter(measured.fields, budget.fields)?;
    let planned_work = repeated_counter(measured.work_bytes, budget.work_bytes)?;
    let planned_components =
        repeated_counter(measured.components_scanned, budget.components_scanned)?;
    let planned_references =
        repeated_counter(measured.references_scanned, budget.references_scanned)?;
    budget.preflight_repeat_delta(&measured)?;

    let mut candidate = Vec::new();
    #[cfg(test)]
    record_output_allocation();
    candidate
        .try_reserve_exact(output_size)
        .map_err(|_error| RewriteError::allocation(output_size))?;
    budget.allocation(0)?;
    rewrite_removals_into(source, batch, &mut candidate, &mut budget)?;
    if candidate.len() != output_size {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }

    let candidate_batch =
        batch.with_expected_last_object_identifier(batch.output_last_object_identifier());
    let mut verified = RemovalScanState::new(candidate_batch, &mut budget)?;
    scan_removal_metadata(
        &candidate,
        candidate_batch,
        &mut verified,
        &mut budget,
        true,
    )?;
    verified.validate_candidate()?;
    budget.pad_repeated_counters(
        planned_fields,
        planned_work,
        planned_components,
        planned_references,
    )?;
    budget.output_bytes = candidate.len();
    budget.retained_bytes = candidate.len();
    Ok(RewriteOutput {
        bytes: candidate,
        report: budget.report(),
    })
}

#[cfg(test)]
mod tests;
