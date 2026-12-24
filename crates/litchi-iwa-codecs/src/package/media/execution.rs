use core::fmt;
use core::mem::size_of;

use super::{
    CountSink, DataInfoContentReplacement, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    InvalidReason, MediaRewriteBatch, VecSink, data_info_matches, inspect_package_metadata_media,
    map_decode, owner_matches, rewrite_source, selected_data_info, sort_work, validate_batch,
};

fn postcondition_data_count(
    source: &[u8],
    identifier: u64,
    options: DecodeOptions,
) -> Result<usize, RewriteError> {
    data_info_matches(source, identifier, options).map(|(count, _unknown)| count)
}

fn verify_postconditions(
    candidate: &[u8],
    options: DecodeOptions,
    batch: MediaRewriteBatch<'_>,
    requirements: RewriteExecutionRequirements,
) -> Result<(), RewriteError> {
    let candidate_options = options
        .with_max_message_bytes(candidate.len().max(options.max_message_bytes))
        .with_max_work_bytes(requirements.work_bytes)
        .with_max_fields(options.max_fields.max(requirements.fields))
        .with_max_components(options.max_components.max(requirements.components))
        .with_max_data_records(options.max_data_records.max(requirements.data_records))
        .with_max_owners(options.max_owners.max(requirements.owners));
    let _report =
        inspect_package_metadata_media(candidate, candidate_options).map_err(map_decode)?;
    for addition in batch.data_additions.iter().copied() {
        if postcondition_data_count(candidate, addition.identifier, candidate_options)? != 1 {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    for removal in batch.data_removals.iter().copied() {
        if postcondition_data_count(candidate, removal.identifier, candidate_options)? != 0 {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    for replacement in batch.data_replacements.iter().copied() {
        let snapshot = selected_data_info(candidate, replacement.identifier, candidate_options)?;
        if snapshot.digest() != replacement.replacement_digest
            || snapshot.materialized_length() != Some(replacement.replacement_materialized_length)
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    for addition in batch.owner_additions.iter().copied() {
        let facts = owner_matches(
            candidate,
            addition.component,
            addition.data_identifier,
            addition.object_identifier,
        )?;
        if facts.components != 1 || facts.parents != 1 || facts.owners != 1 {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    for removal in batch.owner_removals.iter().copied() {
        let facts = owner_matches(
            candidate,
            removal.component,
            removal.data_identifier,
            removal.object_identifier,
        )?;
        if facts.owners != 0 {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    for update in batch.owner_updates.iter().copied() {
        let facts = owner_matches(
            candidate,
            update.component,
            update.data_identifier,
            update.object_identifier,
        )?;
        if facts.components != 1
            || facts.parents != 1
            || facts.owners != 1
            || facts.owner_count != update.new_count as usize
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    Ok(())
}

/// Output-free semantic validation and exact sizing for one media metadata
/// transaction.
#[derive(Debug)]
pub struct PreparedPackageMetadataMediaRewrite<'source> {
    source: &'source [u8],
    batch: MediaRewriteBatch<'source>,
    options: DecodeOptions,
    output_size: usize,
    source_report: DecodeReport,
    requirements: RewriteExecutionRequirements,
}

impl PreparedPackageMetadataMediaRewrite<'_> {
    #[must_use]
    pub const fn source_report(&self) -> DecodeReport {
        self.source_report
    }

    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn output_size(&self) -> usize {
        self.output_size
    }

    /// Allocate exactly one candidate after independently checking execution
    /// limits, then verify the candidate before returning it.
    pub fn execute(
        self,
        limits: RewriteExecutionLimits,
    ) -> Result<MediaRewriteOutput, RewriteError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.output_size)
            .map_err(|_error| RewriteError::allocation(self.output_size))?;
        let mut sink = VecSink {
            output: &mut output,
        };
        rewrite_source(
            self.source,
            self.batch,
            self.options.max_output_bytes,
            &mut sink,
        )?;
        if output.len() != self.output_size {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        verify_postconditions(&output, self.options, self.batch, self.requirements)?;
        Ok(MediaRewriteOutput {
            bytes: output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.output_size,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.source_report.max_depth,
                components: self.source_report.components,
                data_records: self.source_report.data_records,
                owners: self.source_report.owners,
                data_additions: self.batch.data_additions.len(),
                data_removals: self.batch.data_removals.len(),
                data_replacements: self.batch.data_replacements.len(),
                owner_additions: self.batch.owner_additions.len(),
                owner_removals: self.batch.owner_removals.len(),
                owner_updates: self.batch.owner_updates.len(),
                allocations: 1,
                retained_bytes: self.output_size,
                scratch_bytes: 0,
            },
        })
    }
}

fn check_execution_limits(
    required: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), RewriteError> {
    if required.output_bytes > limits.max_output_bytes {
        return Err(RewriteError::limited(DecodeLimit::OutputBytes {
            observed: required.output_bytes,
            maximum: limits.max_output_bytes,
        }));
    }
    if required.fields > limits.max_fields {
        return Err(RewriteError::limited(DecodeLimit::Fields {
            observed: required.fields,
            maximum: limits.max_fields,
        }));
    }
    if required.work_bytes > limits.max_work_bytes {
        return Err(RewriteError::limited(DecodeLimit::Work {
            observed: required.work_bytes,
            maximum: limits.max_work_bytes,
        }));
    }
    if required.components > limits.max_components {
        return Err(RewriteError::limited(DecodeLimit::Components {
            observed: required.components,
            maximum: limits.max_components,
        }));
    }
    if required.data_records > limits.max_data_records {
        return Err(RewriteError::limited(DecodeLimit::DataRecords {
            observed: required.data_records,
            maximum: limits.max_data_records,
        }));
    }
    if required.owners > limits.max_owners {
        return Err(RewriteError::limited(DecodeLimit::Owners {
            observed: required.owners,
            maximum: limits.max_owners,
        }));
    }
    if required.allocations > limits.max_allocations
        || required.retained_bytes > limits.max_retained_bytes
        || required.scratch_bytes > limits.max_scratch_bytes
    {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }
    Ok(())
}

/// Bound the strict candidate scan without materializing candidate bytes.
///
/// The uniqueness audit now has one source pass plus bounded fixed-width key
/// sorting. Four width passes cover the root and the handwritten nested
/// parser's maximum depth; the candidate sort bound accounts for records
/// added by the transaction. This remains finite and linear in candidate
/// bytes instead of inheriting the old full-payload rescan multiplier.
fn candidate_scan_work_bound(
    source_report: DecodeReport,
    output_size: usize,
    batch: MediaRewriteBatch<'_>,
) -> usize {
    let growth = output_size.saturating_sub(source_report.input_bytes);
    let candidate_data_records = source_report
        .data_records
        .saturating_add(batch.data_additions.len())
        .saturating_sub(batch.data_removals.len());
    let candidate_references = source_report
        .data_references
        .saturating_add(batch.owner_additions.len());
    let candidate_owners = source_report
        .owners
        .saturating_add(batch.owner_additions.len())
        .saturating_sub(batch.owner_removals.len());
    let candidate_sort_work = sort_work(candidate_data_records)
        .saturating_add(sort_work(candidate_references))
        .saturating_add(sort_work(candidate_owners))
        .saturating_mul(size_of::<u64>())
        .saturating_add(
            sort_work(source_report.components)
                .saturating_mul(size_of::<u64>().saturating_add(source_report.max_locator_bytes)),
        );
    let nested_width_passes = 4usize;
    source_report
        .work_bytes
        .saturating_add(growth.saturating_mul(nested_width_passes))
        .saturating_add(candidate_sort_work)
}

fn source_validation_passes(batch: MediaRewriteBatch<'_>) -> usize {
    batch
        .data_additions
        .len()
        .saturating_mul(2)
        .saturating_add(batch.data_removals.len().saturating_mul(6))
        .saturating_add(batch.data_replacements.len().saturating_mul(3))
        .saturating_add(batch.owner_additions.len().saturating_mul(6))
        .saturating_add(batch.owner_removals.len().saturating_mul(3))
        .saturating_add(batch.owner_updates.len().saturating_mul(6))
}

fn candidate_validation_passes(batch: MediaRewriteBatch<'_>) -> usize {
    batch
        .data_additions
        .len()
        .saturating_mul(2)
        .saturating_add(batch.data_removals.len().saturating_mul(2))
        .saturating_add(batch.data_replacements.len().saturating_mul(3))
        .saturating_add(batch.owner_additions.len().saturating_mul(3))
        .saturating_add(batch.owner_removals.len().saturating_mul(3))
        .saturating_add(batch.owner_updates.len().saturating_mul(3))
}

/// Prepare one atomic PackageMetadata media rewrite.
pub fn prepare_package_metadata_media_rewrite<'source>(
    source: &'source [u8],
    batch: MediaRewriteBatch<'source>,
    options: DecodeOptions,
) -> Result<PreparedPackageMetadataMediaRewrite<'source>, RewriteError> {
    let source_report = inspect_package_metadata_media(source, options).map_err(map_decode)?;
    validate_batch(source, options, batch, source_report)?;
    let mut count = CountSink { len: 0 };
    // The sizing pass must not report an output ceiling as an input-byte
    // failure.  It counts with a checked usize accumulator; the operation's
    // candidate ceiling is classified immediately below.
    rewrite_source(source, batch, usize::MAX, &mut count)?;
    let output_size = count.len;
    if output_size > options.max_output_bytes {
        return Err(RewriteError::limited(DecodeLimit::OutputBytes {
            observed: output_size,
            maximum: options.max_output_bytes,
        }));
    }
    let fields = source_report
        .fields
        .saturating_mul(3)
        .saturating_add(
            source_report
                .fields
                .saturating_mul(batch.data_replacements.len()),
        )
        // A canonical DataInfo addition contributes its root envelope plus
        // five inner fields.  Keep this independent of the existing source
        // field slack so a batch of additions cannot pass an undercharged
        // exact limit.
        .saturating_add(batch.data_additions.len().saturating_mul(6))
        .saturating_add(batch.data_replacements.len().saturating_mul(6))
        // A missing ComponentDataReference owner append may emit the
        // reference envelope, data identifier, owner envelope, and both
        // owner identity/count fields.  Seven is a conservative field
        // budget that also covers the rewritten component envelope.
        .saturating_add(batch.owner_additions.len().saturating_mul(7))
        .saturating_add(batch.owner_updates.len().saturating_mul(5))
        .saturating_add(
            batch
                .data_metadata_map_source
                .filter(|_source| !batch.data_removals.is_empty())
                .map_or(0, |map_source| {
                    map_source
                        .fields()
                        .saturating_mul(batch.data_removals.len().saturating_add(1))
                }),
        );
    // Preparation scans the source once, sizes the raw-preserving stream,
    // and execution writes plus verifies one candidate.  Charge the source
    // scan and two output-width passes; this is finite, deterministic, and
    // leaves `for_source` useful for ordinary small additions.
    let rewrite_work = source_report
        .work_bytes
        .saturating_add(output_size.saturating_mul(2));
    let rewrite_work = rewrite_work.saturating_add(
        source_report
            .input_bytes
            .saturating_mul(batch.data_replacements.len()),
    );
    let candidate_work = candidate_scan_work_bound(source_report, output_size, batch);
    // Validation and postcondition checks revisit selected source/candidate
    // records independently of the strict full scan. Charge those bounded
    // traversals as part of the caller's preflight budget as well.
    let source_validation_work = source_report
        .input_bytes
        .saturating_mul(source_validation_passes(batch));
    let candidate_validation_work = output_size.saturating_mul(candidate_validation_passes(batch));
    let validation_work = source_validation_work.saturating_add(candidate_validation_work);
    let map_work = batch
        .data_metadata_map_source
        .filter(|_source| !batch.data_removals.is_empty())
        .map_or(0, |map_source| {
            map_source.work_bytes().saturating_add(
                map_source
                    .lookup_work_bytes()
                    .saturating_mul(batch.data_removals.len()),
            )
        });
    let work_bytes = rewrite_work
        .saturating_add(validation_work)
        .saturating_add(candidate_work)
        .saturating_add(map_work);
    if fields > options.max_fields {
        return Err(RewriteError::limited(DecodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        }));
    }
    if work_bytes > options.max_work_bytes {
        return Err(RewriteError::limited(DecodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let mut candidate_depth = source_report.max_depth;
    if !batch.data_additions.is_empty() {
        candidate_depth = candidate_depth.max(2);
    }
    if !batch.owner_additions.is_empty()
        || !batch.owner_removals.is_empty()
        || !batch.owner_updates.is_empty()
    {
        candidate_depth = candidate_depth.max(4);
    }
    if candidate_depth > options.max_depth {
        return Err(RewriteError::limited(DecodeLimit::Nesting {
            observed: candidate_depth,
            maximum: options.max_depth,
        }));
    }
    let candidate_components = source_report.components;
    let candidate_data_records = source_report
        .data_records
        .saturating_add(batch.data_additions.len())
        .saturating_sub(batch.data_removals.len());
    let candidate_owners = source_report
        .owners
        .saturating_add(batch.owner_additions.len())
        .saturating_sub(batch.owner_removals.len());
    if candidate_components > options.max_components {
        return Err(RewriteError::limited(DecodeLimit::Components {
            observed: candidate_components,
            maximum: options.max_components,
        }));
    }
    if candidate_data_records > options.max_data_records {
        return Err(RewriteError::limited(DecodeLimit::DataRecords {
            observed: candidate_data_records,
            maximum: options.max_data_records,
        }));
    }
    if candidate_owners > options.max_owners {
        return Err(RewriteError::limited(DecodeLimit::Owners {
            observed: candidate_owners,
            maximum: options.max_owners,
        }));
    }
    let requirements = RewriteExecutionRequirements {
        output_bytes: output_size,
        fields,
        work_bytes,
        components: candidate_components,
        data_records: candidate_data_records,
        owners: candidate_owners,
        data_replacements: batch.data_replacements.len(),
        allocations: 1,
        retained_bytes: output_size,
        scratch_bytes: 0,
    };
    Ok(PreparedPackageMetadataMediaRewrite {
        source,
        batch,
        options,
        output_size,
        source_report,
        requirements,
    })
}

/// Convenience one-shot atomic rewrite using exact limits derived from the
/// source and operation-local preflight.
pub fn rewrite_package_metadata_media(
    source: &[u8],
    batch: MediaRewriteBatch<'_>,
    options: DecodeOptions,
) -> Result<MediaRewriteOutput, RewriteError> {
    let prepared = prepare_package_metadata_media_rewrite(source, batch, options)?;
    let limits = prepared.execution_requirements().exact_limits();
    prepared.execute(limits)
}

/// Prepare only DataInfo digest/length replacements while retaining the same
/// bounded planner and execution report as the general metadata transaction.
///
/// This convenience entry point is useful to format owners that have no
/// owner-list edits to stage.  Multiple replacements are evaluated against
/// one source snapshot and published atomically.
pub fn prepare_package_metadata_media_content_replacements<'source>(
    source: &'source [u8],
    replacements: &'source [DataInfoContentReplacement<'source>],
    options: DecodeOptions,
) -> Result<PreparedPackageMetadataMediaRewrite<'source>, RewriteError> {
    prepare_package_metadata_media_rewrite(
        source,
        MediaRewriteBatch::empty().with_data_replacements(replacements),
        options,
    )
}

/// Apply one or more strict DataInfo digest/length replacements atomically.
pub fn rewrite_package_metadata_media_content_replacements<'source>(
    source: &'source [u8],
    replacements: &'source [DataInfoContentReplacement<'source>],
    options: DecodeOptions,
) -> Result<MediaRewriteOutput, RewriteError> {
    let prepared =
        prepare_package_metadata_media_content_replacements(source, replacements, options)?;
    let limits = prepared.execution_requirements().exact_limits();
    prepared.execute(limits)
}

/// Apply one strict DataInfo digest/length replacement without requiring a
/// caller-owned one-element slice.
pub fn rewrite_package_metadata_media_content_replacement(
    source: &[u8],
    replacement: DataInfoContentReplacement<'_>,
    options: DecodeOptions,
) -> Result<MediaRewriteOutput, RewriteError> {
    let replacements = [replacement];
    rewrite_package_metadata_media_content_replacements(source, &replacements, options)
}

/// Additional allocation and retention limits for executing a prepared
/// rewrite.  The source is always borrowed; only the returned candidate is
/// retained.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub max_output_bytes: usize,
    pub max_fields: usize,
    pub max_work_bytes: usize,
    pub max_components: usize,
    pub max_data_records: usize,
    pub max_owners: usize,
    pub max_allocations: usize,
    pub max_retained_bytes: usize,
    pub max_scratch_bytes: usize,
}

/// Exact operation resources required by an allocation-bearing rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    components: usize,
    data_records: usize,
    owners: usize,
    data_replacements: usize,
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
    pub const fn components(self) -> usize {
        self.components
    }
    #[must_use]
    pub const fn data_records(self) -> usize {
        self.data_records
    }
    #[must_use]
    pub const fn owners(self) -> usize {
        self.owners
    }
    /// Number of compare-and-set DataInfo content replacements validated by
    /// this prepared transaction.
    #[must_use]
    pub const fn data_replacements(self) -> usize {
        self.data_replacements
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

    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            max_output_bytes: self.output_bytes,
            max_fields: self.fields,
            max_work_bytes: self.work_bytes,
            max_components: self.components,
            max_data_records: self.data_records,
            max_owners: self.owners,
            max_allocations: self.allocations,
            max_retained_bytes: self.retained_bytes,
            max_scratch_bytes: self.scratch_bytes,
        }
    }
}

/// Candidate bytes and exact resource report.
#[derive(Debug, PartialEq, Eq)]
pub struct MediaRewriteOutput {
    bytes: Vec<u8>,
    report: RewriteReport,
}

impl MediaRewriteOutput {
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

/// Exact resources consumed by the candidate publication.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    components: usize,
    data_records: usize,
    owners: usize,
    data_additions: usize,
    data_removals: usize,
    data_replacements: usize,
    owner_additions: usize,
    owner_removals: usize,
    owner_updates: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl RewriteReport {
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
    pub const fn components(self) -> usize {
        self.components
    }
    #[must_use]
    pub const fn data_records(self) -> usize {
        self.data_records
    }
    #[must_use]
    pub const fn owners(self) -> usize {
        self.owners
    }
    #[must_use]
    pub const fn data_additions(self) -> usize {
        self.data_additions
    }
    #[must_use]
    pub const fn data_removals(self) -> usize {
        self.data_removals
    }
    #[must_use]
    pub const fn data_replacements(self) -> usize {
        self.data_replacements
    }
    #[must_use]
    pub const fn owner_additions(self) -> usize {
        self.owner_additions
    }
    #[must_use]
    pub const fn owner_removals(self) -> usize {
        self.owner_removals
    }
    #[must_use]
    pub const fn owner_updates(self) -> usize {
        self.owner_updates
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

/// Atomic rewrite failure.  No candidate bytes are returned on an error.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteError {
    limit: Option<DecodeLimit>,
    reason: Option<InvalidReason>,
    allocation: Option<usize>,
}

impl RewriteError {
    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        self.limit
    }
    #[must_use]
    pub const fn invalid_reason(self) -> Option<InvalidReason> {
        self.reason
    }
    #[must_use]
    pub const fn allocation_request(self) -> Option<usize> {
        self.allocation
    }
    pub(super) const fn from_decode(error: DecodeError) -> Self {
        Self {
            limit: error.limit,
            reason: error.reason,
            allocation: None,
        }
    }
    pub(super) const fn limited(limit: DecodeLimit) -> Self {
        Self {
            limit: Some(limit),
            reason: None,
            allocation: None,
        }
    }
    pub(super) const fn invalid(reason: InvalidReason) -> Self {
        Self {
            limit: None,
            reason: Some(reason),
            allocation: None,
        }
    }
    const fn allocation(bytes: usize) -> Self {
        Self {
            limit: None,
            reason: None,
            allocation: Some(bytes),
        }
    }
}

impl fmt::Display for RewriteError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid PackageMetadata media rewrite")
    }
}

impl std::error::Error for RewriteError {}
