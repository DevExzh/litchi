use core::num::NonZeroU64;

use super::{
    ComponentSelector, DataInfoAddition, DataInfoContentReplacement, DataInfoRemoval,
    DataReferenceOwnerAddition, DataReferenceOwnerCountUpdate, DataReferenceOwnerRemoval,
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, InvalidReason, MediaRewriteBatch,
    RewriteError, SHA1_DIGEST_BYTES, data_info_matches, data_references_removed_after_owner_batch,
    operation_component_matches, owner_matches, selected_data_info, validate_optional_name,
    validate_required_name,
};

pub(super) fn map_decode(error: DecodeError) -> RewriteError {
    RewriteError::from_decode(error)
}

fn validate_addition(
    addition: DataInfoAddition<'_>,
    options: DecodeOptions,
) -> Result<(), RewriteError> {
    if NonZeroU64::new(addition.identifier).is_none() {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    if addition.digest.len() > options.max_digest_bytes {
        return Err(RewriteError::limited(DecodeLimit::DigestBytes {
            observed: addition.digest.len(),
            maximum: options.max_digest_bytes,
        }));
    }
    if addition.digest.len() != SHA1_DIGEST_BYTES {
        return Err(RewriteError::invalid(InvalidReason::InvalidDigest));
    }
    validate_required_name(addition.preferred_file_name, options).map_err(map_decode)?;
    if let Some(file_name) = addition.file_name {
        validate_optional_name(file_name, options).map_err(map_decode)?;
    }
    Ok(())
}

fn validate_content_replacement(
    replacement: DataInfoContentReplacement<'_>,
    options: DecodeOptions,
) -> Result<(), RewriteError> {
    validate_nonzero(replacement.identifier)?;
    for digest in [replacement.expected_digest, replacement.replacement_digest] {
        if digest.len() > options.max_digest_bytes {
            return Err(RewriteError::limited(DecodeLimit::DigestBytes {
                observed: digest.len(),
                maximum: options.max_digest_bytes,
            }));
        }
        if digest.len() != SHA1_DIGEST_BYTES {
            return Err(RewriteError::invalid(InvalidReason::InvalidDigest));
        }
    }
    Ok(())
}

pub(super) fn validate_nonzero(value: u64) -> Result<(), RewriteError> {
    NonZeroU64::new(value)
        .map(|_value| ())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))
}

fn same_component(left: ComponentSelector<'_>, right: ComponentSelector<'_>) -> bool {
    left.identifier == right.identifier && left.locator == right.locator
}

fn data_addition_duplicate(
    additions: &[DataInfoAddition<'_>],
    index: usize,
    identifier: u64,
) -> bool {
    additions[..index]
        .iter()
        .any(|addition| addition.identifier == identifier)
}

fn data_removal_duplicate(removals: &[DataInfoRemoval], index: usize, identifier: u64) -> bool {
    removals[..index]
        .iter()
        .any(|removal| removal.identifier == identifier)
}

fn data_replacement_duplicate(
    replacements: &[DataInfoContentReplacement<'_>],
    index: usize,
    identifier: u64,
) -> bool {
    replacements[..index]
        .iter()
        .any(|replacement| replacement.identifier == identifier)
}

fn owner_addition_duplicate(
    additions: &[DataReferenceOwnerAddition<'_>],
    index: usize,
    addition: DataReferenceOwnerAddition<'_>,
) -> bool {
    additions[..index].iter().any(|candidate| {
        same_component(candidate.component, addition.component)
            && candidate.data_identifier == addition.data_identifier
            && candidate.object_identifier == addition.object_identifier
    })
}

fn owner_removal_duplicate(
    removals: &[DataReferenceOwnerRemoval<'_>],
    index: usize,
    removal: DataReferenceOwnerRemoval<'_>,
) -> bool {
    removals[..index].iter().any(|candidate| {
        same_component(candidate.component, removal.component)
            && candidate.data_identifier == removal.data_identifier
            && candidate.object_identifier == removal.object_identifier
    })
}

fn owner_addition_conflicts_with_removal(
    addition: DataReferenceOwnerAddition<'_>,
    removals: &[DataReferenceOwnerRemoval<'_>],
) -> bool {
    removals.iter().any(|removal| {
        same_component(addition.component, removal.component)
            && addition.data_identifier == removal.data_identifier
            && addition.object_identifier == removal.object_identifier
    })
}

fn owner_removal_conflicts_with_addition(
    removal: DataReferenceOwnerRemoval<'_>,
    additions: &[DataReferenceOwnerAddition<'_>],
) -> bool {
    additions.iter().any(|addition| {
        same_component(addition.component, removal.component)
            && addition.data_identifier == removal.data_identifier
            && addition.object_identifier == removal.object_identifier
    })
}

fn owner_update_duplicate(
    updates: &[DataReferenceOwnerCountUpdate<'_>],
    index: usize,
    update: DataReferenceOwnerCountUpdate<'_>,
) -> bool {
    updates[..index].iter().any(|candidate| {
        same_component(candidate.component, update.component)
            && candidate.data_identifier == update.data_identifier
            && candidate.object_identifier == update.object_identifier
    })
}

fn owner_update_conflicts_with_addition(
    update: DataReferenceOwnerCountUpdate<'_>,
    additions: &[DataReferenceOwnerAddition<'_>],
) -> bool {
    additions.iter().any(|addition| {
        same_component(addition.component, update.component)
            && addition.data_identifier == update.data_identifier
            && addition.object_identifier == update.object_identifier
    })
}

fn owner_update_conflicts_with_removal(
    update: DataReferenceOwnerCountUpdate<'_>,
    removals: &[DataReferenceOwnerRemoval<'_>],
) -> bool {
    removals.iter().any(|removal| {
        same_component(removal.component, update.component)
            && removal.data_identifier == update.data_identifier
            && removal.object_identifier == update.object_identifier
    })
}

fn owner_addition_conflicts_with_update(
    addition: DataReferenceOwnerAddition<'_>,
    updates: &[DataReferenceOwnerCountUpdate<'_>],
) -> bool {
    updates.iter().any(|update| {
        same_component(addition.component, update.component)
            && addition.data_identifier == update.data_identifier
            && addition.object_identifier == update.object_identifier
    })
}

fn owner_removal_conflicts_with_update(
    removal: DataReferenceOwnerRemoval<'_>,
    updates: &[DataReferenceOwnerCountUpdate<'_>],
) -> bool {
    updates.iter().any(|update| {
        same_component(removal.component, update.component)
            && removal.data_identifier == update.data_identifier
            && removal.object_identifier == update.object_identifier
    })
}

fn data_present_after(
    source_count: usize,
    identifier: u64,
    additions: &[DataInfoAddition<'_>],
    removals: &[DataInfoRemoval],
) -> bool {
    if removals
        .iter()
        .any(|removal| removal.identifier == identifier)
    {
        return false;
    }
    source_count == 1
        || additions
            .iter()
            .any(|addition| addition.identifier == identifier)
}

pub(super) fn validate_batch(
    source: &[u8],
    options: DecodeOptions,
    batch: MediaRewriteBatch<'_>,
    report: DecodeReport,
) -> Result<(), RewriteError> {
    let operation_count = batch
        .data_additions
        .len()
        .checked_add(batch.data_removals.len())
        .and_then(|value| value.checked_add(batch.data_replacements.len()))
        .and_then(|value| value.checked_add(batch.owner_additions.len()))
        .and_then(|value| value.checked_add(batch.owner_removals.len()))
        .and_then(|value| value.checked_add(batch.owner_updates.len()))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if operation_count > options.max_fields {
        return Err(RewriteError::limited(DecodeLimit::Fields {
            observed: operation_count,
            maximum: options.max_fields,
        }));
    }

    if !batch.data_removals.is_empty() && report.data_metadata_map_present {
        let map_source = batch
            .data_metadata_map_source
            .ok_or_else(|| RewriteError::invalid(InvalidReason::DataInfoMetadataMapDependency))?;
        if report.data_metadata_map_has_unknown_fields()
            || map_source.has_unknown_fields()
            || report.data_metadata_map_identifier() != Some(map_source.object_identifier())
            || map_source.entries() > options.max_data_records
            || map_source.max_depth() > options.max_depth
        {
            return Err(RewriteError::invalid(
                InvalidReason::DataInfoMetadataMapDependency,
            ));
        }
        let map_passes = batch.data_removals.len().saturating_add(1);
        let map_fields = map_source.fields().saturating_mul(map_passes);
        let map_work = map_source.work_bytes().saturating_add(
            map_source
                .lookup_work_bytes()
                .saturating_mul(batch.data_removals.len()),
        );
        if report.fields.saturating_add(map_fields) > options.max_fields {
            return Err(RewriteError::limited(DecodeLimit::Fields {
                observed: report.fields.saturating_add(map_fields),
                maximum: options.max_fields,
            }));
        }
        if report.work_bytes.saturating_add(map_work) > options.max_work_bytes {
            return Err(RewriteError::limited(DecodeLimit::Work {
                observed: report.work_bytes.saturating_add(map_work),
                maximum: options.max_work_bytes,
            }));
        }
    }

    for (index, addition) in batch.data_additions.iter().copied().enumerate() {
        validate_addition(addition, options)?;
        if data_addition_duplicate(batch.data_additions, index, addition.identifier)
            || batch
                .data_removals
                .iter()
                .any(|removal| removal.identifier == addition.identifier)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateOperation));
        }
        let (count, _unknown) = data_info_matches(source, addition.identifier, options)?;
        if count != 0 {
            return Err(RewriteError::invalid(InvalidReason::ExistingDataCollision));
        }
    }

    for (index, removal) in batch.data_removals.iter().copied().enumerate() {
        validate_nonzero(removal.identifier)?;
        if data_removal_duplicate(batch.data_removals, index, removal.identifier)
            || batch
                .data_additions
                .iter()
                .any(|addition| addition.identifier == removal.identifier)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateOperation));
        }
        if report.data_metadata_map_present {
            let map_source = batch.data_metadata_map_source.ok_or_else(|| {
                RewriteError::invalid(InvalidReason::DataInfoMetadataMapDependency)
            })?;
            if map_source.has_unknown_fields()
                || report.data_metadata_map_has_unknown_fields()
                || map_source.object_identifier()
                    != report.data_metadata_map_identifier().unwrap_or_default()
                || map_source
                    .contains_data_identifier(removal.identifier, options)
                    .map_err(map_decode)?
            {
                return Err(RewriteError::invalid(
                    InvalidReason::DataInfoMetadataMapDependency,
                ));
            }
        } else if batch.data_metadata_map_source.is_some() {
            return Err(RewriteError::invalid(
                InvalidReason::DataInfoMetadataMapDependency,
            ));
        }
        let (count, unknown) = data_info_matches(source, removal.identifier, options)?;
        if count == 0 {
            return Err(RewriteError::invalid(InvalidReason::DataInfoNotFound));
        }
        if count != 1 {
            return Err(RewriteError::invalid(InvalidReason::DuplicateDataInfo));
        }
        if unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        if batch
            .owner_additions
            .iter()
            .any(|addition| addition.data_identifier == removal.identifier)
            || batch
                .owner_updates
                .iter()
                .any(|update| update.data_identifier == removal.identifier)
        {
            return Err(RewriteError::invalid(InvalidReason::ConflictingOperation));
        }
        if !data_references_removed_after_owner_batch(
            source,
            removal.identifier,
            batch.owner_removals,
        )? {
            return Err(RewriteError::invalid(InvalidReason::DataInfoReferenced));
        }
    }

    for (index, replacement) in batch.data_replacements.iter().copied().enumerate() {
        validate_content_replacement(replacement, options)?;
        if data_replacement_duplicate(batch.data_replacements, index, replacement.identifier)
            || batch
                .data_additions
                .iter()
                .any(|addition| addition.identifier == replacement.identifier)
            || batch
                .data_removals
                .iter()
                .any(|removal| removal.identifier == replacement.identifier)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateOperation));
        }
        let snapshot = selected_data_info(source, replacement.identifier, options)?;
        if snapshot.has_unknown_fields()
            || snapshot.digest() != replacement.expected_digest
            || snapshot.materialized_length() != Some(replacement.expected_materialized_length)
        {
            return Err(RewriteError::invalid(if snapshot.has_unknown_fields() {
                InvalidReason::UnknownSelectedRecord
            } else {
                InvalidReason::DataInfoContentMismatch
            }));
        }
    }

    for (index, addition) in batch.owner_additions.iter().copied().enumerate() {
        validate_nonzero(addition.component.identifier)?;
        validate_nonzero(addition.data_identifier)?;
        validate_nonzero(addition.object_identifier)?;
        if addition.count == 0 {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        if owner_addition_duplicate(batch.owner_additions, index, addition)
            || owner_addition_conflicts_with_removal(addition, batch.owner_removals)
            || owner_addition_conflicts_with_update(addition, batch.owner_updates)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateOperation));
        }
        let (components, unknown) =
            operation_component_matches(source, addition.component, options)?;
        if components == 0 {
            return Err(RewriteError::invalid(InvalidReason::ComponentNotFound));
        }
        if unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        let owner = owner_matches(
            source,
            addition.component,
            addition.data_identifier,
            addition.object_identifier,
        )?;
        if owner.owners != 0 {
            return Err(RewriteError::invalid(InvalidReason::ExistingOwnerCollision));
        }
        if owner.parents > 1 {
            return Err(RewriteError::invalid(InvalidReason::DuplicateDataInfo));
        }
        if owner.parents == 1 && owner.parent_unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        let (data_count, _unknown) = data_info_matches(source, addition.data_identifier, options)?;
        if !data_present_after(
            data_count,
            addition.data_identifier,
            batch.data_additions,
            batch.data_removals,
        ) {
            return Err(RewriteError::invalid(InvalidReason::DataInfoNotFound));
        }
    }

    for (index, removal) in batch.owner_removals.iter().copied().enumerate() {
        validate_nonzero(removal.component.identifier)?;
        validate_nonzero(removal.data_identifier)?;
        validate_nonzero(removal.object_identifier)?;
        if removal.expected_count == 0 {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        if owner_removal_duplicate(batch.owner_removals, index, removal)
            || owner_removal_conflicts_with_addition(removal, batch.owner_additions)
            || owner_removal_conflicts_with_update(removal, batch.owner_updates)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateOperation));
        }
        let facts = owner_matches(
            source,
            removal.component,
            removal.data_identifier,
            removal.object_identifier,
        )?;
        if facts.components == 0 {
            return Err(RewriteError::invalid(InvalidReason::ComponentNotFound));
        }
        if facts.component_unknown || facts.parent_unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        if facts.parents == 0 || facts.owners == 0 {
            return Err(RewriteError::invalid(InvalidReason::OwnerNotFound));
        }
        if facts.owners != 1 || facts.owner_count != removal.expected_count as usize {
            return Err(RewriteError::invalid(InvalidReason::ExistingOwnerCollision));
        }
    }

    for (index, update) in batch.owner_updates.iter().copied().enumerate() {
        validate_nonzero(update.component.identifier)?;
        validate_nonzero(update.data_identifier)?;
        validate_nonzero(update.object_identifier)?;
        if update.expected_count == 0 || update.new_count == 0 {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        if owner_update_duplicate(batch.owner_updates, index, update)
            || owner_update_conflicts_with_addition(update, batch.owner_additions)
            || owner_update_conflicts_with_removal(update, batch.owner_removals)
        {
            return Err(RewriteError::invalid(InvalidReason::ConflictingOperation));
        }
        let (components, unknown) = operation_component_matches(source, update.component, options)?;
        if components == 0 {
            return Err(RewriteError::invalid(InvalidReason::ComponentNotFound));
        }
        if unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        let facts = owner_matches(
            source,
            update.component,
            update.data_identifier,
            update.object_identifier,
        )?;
        if facts.components == 0 {
            return Err(RewriteError::invalid(InvalidReason::ComponentNotFound));
        }
        if facts.component_unknown || facts.parent_unknown {
            return Err(RewriteError::invalid(InvalidReason::UnknownSelectedRecord));
        }
        if facts.parents == 0 || facts.owners == 0 {
            return Err(RewriteError::invalid(InvalidReason::OwnerNotFound));
        }
        if facts.owners != 1 || facts.owner_count != update.expected_count as usize {
            return Err(RewriteError::invalid(InvalidReason::ExistingOwnerCollision));
        }
        let (data_count, _unknown) = data_info_matches(source, update.data_identifier, options)?;
        if !data_present_after(
            data_count,
            update.data_identifier,
            batch.data_additions,
            batch.data_removals,
        ) {
            return Err(RewriteError::invalid(InvalidReason::DataInfoNotFound));
        }
    }
    Ok(())
}
