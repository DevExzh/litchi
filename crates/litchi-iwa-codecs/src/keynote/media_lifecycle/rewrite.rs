use super::{
    Budget, BuildChunkLifecycleEdit, BuildLifecycleEdit, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, IdentifierRewrite, Reference, SlideLifecycleEdit, SlideLifecycleSnapshot,
    charge_rewrite_reserve, decode_build_chunk_with_report, decode_build_with_report,
    decode_slide_lifecycle_with_report, emit_build, emit_build_chunk, emit_slide, ensure_output,
    measure_build, measure_build_chunk, measure_slide, parse_build, parse_build_chunk, parse_slide,
    reserve_output, size_of, validate_input,
};

/// Exact accounting for one successful source-preserving rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub(super) input_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    pub(super) changed: bool,
}

impl RewriteReport {
    /// Source bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate output bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Complete strict field visits charged by preparation and readback.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Complete bounded work charged by the rewrite.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest observed nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Number of output allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source and candidate bytes retained by the transaction result.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes charged by the transaction.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether any selected edge or list changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// A prepared slide rewrite holds an immutable source witness until the
/// caller chooses to publish the candidate.  Preparation performs all source
/// validation, topology checks, output sizing, and aggregate budget checks.
#[derive(Debug)]
pub struct PreparedSlideLifecycleRewrite<'source, 'edit> {
    pub(super) source: &'source [u8],
    pub(super) edit: SlideLifecycleEdit<'edit>,
    pub(super) options: DecodeOptions,
    pub(super) snapshot: SlideLifecycleSnapshot<'source>,
    pub(super) output_bytes: usize,
    pub(super) estimated_work_bytes: usize,
}

impl<'source, 'edit> PreparedSlideLifecycleRewrite<'source, 'edit> {
    /// Return the exact immutable source witness used during preparation.
    #[must_use]
    pub const fn source(&self) -> &'source [u8] {
        self.source
    }

    /// Return the exact candidate size calculated before allocation.
    #[must_use]
    pub const fn output_bytes(&self) -> usize {
        self.output_bytes
    }

    /// Return the source snapshot used to validate the edit.
    #[must_use]
    pub const fn snapshot(&self) -> &SlideLifecycleSnapshot<'source> {
        &self.snapshot
    }

    /// Emit, strictly read back, and return the candidate bytes and report.
    pub fn commit(self) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.output_bytes)
            .map_err(|_| DecodeError::allocation("slide lifecycle output"))?;
        let mut budget = Budget::new(self.source, self.options);
        emit_slide(
            self.source,
            &self.snapshot,
            self.edit,
            self.options,
            &mut budget,
            &mut output,
        )?;
        if output.len() != self.output_bytes {
            return Err(DecodeError::projection());
        }
        let readback_options = self
            .options
            .with_max_message_bytes(self.options.max_message_bytes.max(output.len()));
        let (readback, readback_report) =
            decode_slide_lifecycle_with_report(&output, readback_options)?;
        if !same_slide_semantics(&readback, &self.snapshot, self.edit, &mut budget)? {
            return Err(DecodeError::projection());
        }
        let changed = output.as_slice() != self.source;
        let work_bytes = self
            .estimated_work_bytes
            .saturating_add(budget.work_bytes)
            .saturating_add(readback_report.work_bytes);
        Ok((
            output,
            RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.output_bytes,
                fields: budget.fields.saturating_add(readback_report.fields),
                work_bytes,
                max_depth: budget.max_depth.max(readback_report.max_depth),
                allocations: 1,
                retained_bytes: self.source.len().saturating_add(self.output_bytes),
                scratch_bytes: budget
                    .scratch_bytes
                    .saturating_add(readback_report.scratch_bytes),
                changed,
            },
        ))
    }
}

/// Prepare a source-witnessed slide lifecycle rewrite.
pub fn prepare_slide_lifecycle_rewrite<'source, 'edit>(
    source: &'source [u8],
    edit: SlideLifecycleEdit<'edit>,
    options: DecodeOptions,
) -> Result<PreparedSlideLifecycleRewrite<'source, 'edit>, DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_slide(source, options, &mut budget)?;
    validate_slide_edit(&snapshot, edit, options, &mut budget)?;
    let output_bytes = measure_slide(source, &snapshot, edit, options, &mut budget)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limited(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    // Reserve the future emission and candidate readback in the same
    // operation ledger before a caller can request the output allocation.
    let estimated_work_bytes = output_bytes
        .checked_mul(4)
        .and_then(|value| value.checked_add(budget.work_bytes))
        .ok_or_else(DecodeError::invalid)?;
    if estimated_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: estimated_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(PreparedSlideLifecycleRewrite {
        source,
        edit,
        options,
        snapshot,
        output_bytes,
        estimated_work_bytes,
    })
}

/// Rewrite slide ownership, z-order, build, and build-chunk reference lists.
pub fn rewrite_slide_lifecycle(
    source: &[u8],
    edit: SlideLifecycleEdit<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_slide_lifecycle_with_report(source, edit, options).map(|(output, _)| output)
}

/// Rewrite one slide lifecycle payload with a complete source/output report.
pub fn rewrite_slide_lifecycle_with_report(
    source: &[u8],
    edit: SlideLifecycleEdit<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    prepare_slide_lifecycle_rewrite(source, edit, options)?.commit()
}

/// Rewrite one build's drawable reference while preserving all other fields.
pub fn rewrite_build(
    source: &[u8],
    edit: BuildLifecycleEdit,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_build_with_report(source, edit, options).map(|(output, _)| output)
}

/// Rewrite one build's drawable reference and return exact usage.
pub fn rewrite_build_with_report(
    source: &[u8],
    edit: BuildLifecycleEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_build(source, options, &mut budget)?;
    let current = snapshot
        .drawable
        .ok_or_else(|| DecodeError::missing("KN.BuildArchive.drawable"))?;
    validate_identifier_rewrite(edit.drawable, current.identifier())?;
    if current.identifier() != edit.drawable.source() {
        return Err(DecodeError::unsupported(
            "build drawable rewrite source does not match the witness",
        ));
    }
    let output_bytes = measure_build(source, edit.drawable, options, &mut budget)?;
    ensure_output(output_bytes, options)?;
    charge_rewrite_reserve(&mut budget, output_bytes, options)?;
    let mut output = reserve_output(output_bytes)?;
    emit_build(source, edit.drawable, options, &mut budget, &mut output)?;
    let readback_options =
        options.with_max_message_bytes(options.max_message_bytes.max(output.len()));
    let (readback, report) = decode_build_with_report(&output, readback_options)?;
    if readback.drawable.map(|reference| reference.identifier()) != Some(edit.drawable.target()) {
        return Err(DecodeError::projection());
    }
    let changed = output.as_slice() != source;
    Ok((
        output,
        rewrite_report(source, &budget, &report, output_bytes, changed),
    ))
}

/// Rewrite build and UUID edges in one `KN.BuildChunkArchive` payload.
pub fn rewrite_build_chunk(
    source: &[u8],
    edit: BuildChunkLifecycleEdit,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    rewrite_build_chunk_with_report(source, edit, options).map(|(output, _)| output)
}

/// Rewrite build and UUID edges in one build chunk with exact usage.
pub fn rewrite_build_chunk_with_report(
    source: &[u8],
    edit: BuildChunkLifecycleEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_build_chunk(source, options, &mut budget)?;
    if let Some(rewrite) = edit.build {
        validate_identifier_rewrite(rewrite, snapshot.build.identifier())?;
    }
    if let Some(rewrite) = edit.uuid {
        let source_uuid = snapshot
            .chunk_identifier
            .map(|uuid| uuid.uuid())
            .or_else(|| snapshot.build_id.map(|uuid| uuid.uuid()))
            .ok_or_else(|| DecodeError::missing("KN.BuildChunkArchive.build_id"))?;
        if source_uuid != rewrite.source() {
            return Err(DecodeError::unsupported(
                "build chunk UUID rewrite source does not match the witness",
            ));
        }
        if snapshot
            .chunk_identifier
            .is_some_and(|uuid| uuid.uuid() != source_uuid)
            || snapshot
                .build_id
                .is_some_and(|uuid| uuid.uuid() != source_uuid)
        {
            return Err(DecodeError::unsupported(
                "build chunk contains divergent UUID edges",
            ));
        }
    }
    let output_bytes = measure_build_chunk(source, edit, options, &mut budget)?;
    ensure_output(output_bytes, options)?;
    charge_rewrite_reserve(&mut budget, output_bytes, options)?;
    let mut output = reserve_output(output_bytes)?;
    emit_build_chunk(source, edit, options, &mut budget, &mut output)?;
    let readback_options =
        options.with_max_message_bytes(options.max_message_bytes.max(output.len()));
    let (readback, report) = decode_build_chunk_with_report(&output, readback_options)?;
    if let Some(rewrite) = edit.build {
        if readback.build.identifier() != rewrite.target() {
            return Err(DecodeError::projection());
        }
    }
    if let Some(rewrite) = edit.uuid {
        if readback.chunk_identifier.map(|uuid| uuid.uuid()) != Some(rewrite.target())
            && readback.build_id.map(|uuid| uuid.uuid()) != Some(rewrite.target())
        {
            return Err(DecodeError::projection());
        }
    }
    let changed = output.as_slice() != source;
    Ok((
        output,
        rewrite_report(source, &budget, &report, output_bytes, changed),
    ))
}

fn validate_identifier_rewrite(
    rewrite: IdentifierRewrite,
    current: u64,
) -> Result<(), DecodeError> {
    if rewrite.source == 0 || rewrite.target == 0 {
        return Err(DecodeError::unsupported("zero identifier rewrite"));
    }
    if current != rewrite.source {
        return Err(DecodeError::unsupported(
            "identifier rewrite source does not match the witness",
        ));
    }
    Ok(())
}

fn slide_source_reference_count(snapshot: &SlideLifecycleSnapshot<'_>) -> usize {
    snapshot
        .owned_drawables
        .len()
        .saturating_add(snapshot.drawables_z_order.len())
        .saturating_add(snapshot.builds.len())
        .saturating_add(snapshot.build_chunks.len())
}

fn slide_append_reference_count(edit: SlideLifecycleEdit<'_>) -> usize {
    edit.append_owned_drawables
        .len()
        .saturating_add(edit.append_drawables_z_order.len())
        .saturating_add(edit.append_builds.len())
        .saturating_add(edit.append_build_chunks.len())
}

pub(super) fn charge_slide_lookup_work(
    snapshot: &SlideLifecycleSnapshot<'_>,
    edit: SlideLifecycleEdit<'_>,
    budget: &mut Budget,
    source_passes: usize,
) -> Result<(), DecodeError> {
    let source_count = slide_source_reference_count(snapshot);
    let append_count = slide_append_reference_count(edit);
    let remove_count = edit.remove_identifiers.len();
    let remap_count = edit.remap_identifiers.len();
    let source_lookup_count = remove_count
        .saturating_add(remap_count)
        .saturating_add(append_count);
    let append_lookup_count = source_count
        .saturating_add(remove_count)
        .saturating_add(remap_count);
    let source_work = source_count
        .saturating_mul(source_lookup_count)
        .saturating_mul(source_passes);
    let append_work = append_count.saturating_mul(append_lookup_count);
    budget.charge_work(source_work.saturating_add(append_work))
}

pub(super) fn validate_slide_edit(
    snapshot: &SlideLifecycleSnapshot<'_>,
    edit: SlideLifecycleEdit<'_>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if edit.remove_identifiers.len() > options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: edit.remove_identifiers.len(),
            maximum: options.max_references,
        }));
    }
    if edit.remap_identifiers.len() > options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: edit.remap_identifiers.len(),
            maximum: options.max_references,
        }));
    }
    charge_slide_lookup_work(snapshot, edit, budget, 1)?;
    reject_duplicate_ids(edit.remove_identifiers, budget)?;
    for &identifier in edit.remove_identifiers {
        if identifier == 0 {
            return Err(DecodeError::unsupported("zero removed identifier"));
        }
    }
    budget.charge_work(
        edit.remap_identifiers
            .len()
            .saturating_mul(edit.remap_identifiers.len())
            .saturating_mul(size_of::<IdentifierRewrite>()),
    )?;
    for (index, rewrite) in edit.remap_identifiers.iter().copied().enumerate() {
        validate_identifier_rewrite(rewrite, rewrite.source())?;
        for prior in &edit.remap_identifiers[..index] {
            if prior.source() == rewrite.source()
                || prior.target() == rewrite.target()
                || prior.source() == rewrite.target()
                || prior.target() == rewrite.source()
            {
                return Err(DecodeError::unsupported("ambiguous identifier remap"));
            }
        }
    }
    let source_lists = [
        snapshot.owned_drawables.as_slice(),
        snapshot.drawables_z_order.as_slice(),
        snapshot.builds.as_slice(),
        snapshot.build_chunks.as_slice(),
    ];
    for &identifier in edit.remove_identifiers {
        if !source_lists.iter().any(|list| {
            list.iter()
                .any(|reference| reference.identifier() == identifier)
        }) {
            return Err(DecodeError::unsupported(
                "removed identifier is absent from every slide lifecycle list",
            ));
        }
    }
    let lists = [
        (
            snapshot.owned_drawables.as_slice(),
            edit.append_owned_drawables,
        ),
        (
            snapshot.drawables_z_order.as_slice(),
            edit.append_drawables_z_order,
        ),
        (snapshot.builds.as_slice(), edit.append_builds),
        (snapshot.build_chunks.as_slice(), edit.append_build_chunks),
    ];
    for (existing, appended) in lists {
        if appended.len() > options.max_references
            || existing.len().saturating_add(appended.len()) > options.max_references
        {
            return Err(DecodeError::limited(DecodeLimit::References {
                observed: existing.len().saturating_add(appended.len()),
                maximum: options.max_references,
            }));
        }
        reject_duplicate_ids(appended, budget)?;
        for &identifier in appended {
            if identifier == 0 {
                return Err(DecodeError::unsupported("zero appended identifier"));
            }
            if existing
                .iter()
                .any(|reference| reference.identifier() == identifier)
            {
                return Err(DecodeError::unsupported(
                    "appended identifier duplicates an existing reference",
                ));
            }
            if edit.remove_identifiers.contains(&identifier) {
                return Err(DecodeError::unsupported(
                    "appended identifier is also removed",
                ));
            }
            if edit
                .remap_identifiers
                .iter()
                .any(|rewrite| rewrite.target() == identifier)
            {
                return Err(DecodeError::unsupported(
                    "appended identifier conflicts with a remap target",
                ));
            }
        }
        // The remap source/target checks are list-local.  A package owner
        // separately proves global object-identity uniqueness.
        budget.charge_work(
            existing
                .len()
                .saturating_mul(appended.len())
                .saturating_mul(8),
        )?;
    }
    Ok(())
}

fn reject_duplicate_ids(values: &[u64], budget: &mut Budget) -> Result<(), DecodeError> {
    for (index, &value) in values.iter().enumerate() {
        budget.charge_work(index.saturating_mul(size_of::<u64>()))?;
        if values[..index].contains(&value) {
            return Err(DecodeError::unsupported("duplicate edit identifier"));
        }
    }
    Ok(())
}

pub(super) fn find_remap(remaps: &[IdentifierRewrite], identifier: u64) -> Option<u64> {
    remaps
        .iter()
        .find(|rewrite| rewrite.source() == identifier)
        .map(|rewrite| rewrite.target())
}

pub(super) fn should_remove(removals: &[u64], identifier: u64) -> bool {
    removals.contains(&identifier)
}

fn same_slide_semantics(
    candidate: &SlideLifecycleSnapshot<'_>,
    source: &SlideLifecycleSnapshot<'_>,
    edit: SlideLifecycleEdit<'_>,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    charge_slide_lookup_work(source, edit, budget, 1)?;
    if candidate.style.identifier() != source.style.identifier()
        || candidate.in_document != source.in_document
    {
        return Ok(false);
    }
    let expected = |values: &[Reference<'_>], appended: &[u64]| {
        let mut ids = Vec::new();
        ids.try_reserve(values.len().saturating_add(appended.len()))
            .map_err(|_| DecodeError::allocation("slide semantic readback"))?;
        for value in values {
            if should_remove(edit.remove_identifiers, value.identifier()) {
                continue;
            }
            ids.push(
                find_remap(edit.remap_identifiers, value.identifier())
                    .unwrap_or(value.identifier()),
            );
        }
        ids.extend_from_slice(appended);
        Ok::<Vec<u64>, DecodeError>(ids)
    };
    let check = |actual: &[Reference<'_>], original: &[Reference<'_>], appended: &[u64]| {
        let expected_ids = expected(original, appended)?;
        Ok::<bool, DecodeError>(
            actual
                .iter()
                .map(|reference| reference.identifier())
                .eq(expected_ids),
        )
    };
    Ok(check(
        &candidate.owned_drawables,
        &source.owned_drawables,
        edit.append_owned_drawables,
    )? && check(
        &candidate.drawables_z_order,
        &source.drawables_z_order,
        edit.append_drawables_z_order,
    )? && check(&candidate.builds, &source.builds, edit.append_builds)?
        && check(
            &candidate.build_chunks,
            &source.build_chunks,
            edit.append_build_chunks,
        )?)
}

pub(super) fn rewrite_report(
    source: &[u8],
    budget: &Budget,
    readback: &DecodeReport,
    output_bytes: usize,
    changed: bool,
) -> RewriteReport {
    RewriteReport {
        input_bytes: source.len(),
        output_bytes,
        fields: budget.fields.saturating_add(readback.fields),
        work_bytes: budget.work_bytes.saturating_add(readback.work_bytes),
        max_depth: budget.max_depth.max(readback.max_depth),
        allocations: 1,
        retained_bytes: source.len().saturating_add(output_bytes),
        scratch_bytes: budget.scratch_bytes.saturating_add(readback.scratch_bytes),
        changed,
    }
}
