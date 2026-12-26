use super::{
    Budget, CombinedBatch, ComponentSelector, InvalidReason, RemovalBatch, RewriteError,
    RewriteLimit, RewriteOptions, SaveTokenBatch, validate_batch, validate_batch_duplicates,
    validate_removal_batch, validate_removal_batch_duplicates,
};

pub(super) fn validate_combined_batch(
    transition: CombinedBatch<'_>,
    options: RewriteOptions,
) -> Result<(), RewriteError> {
    let additions = transition
        .additions_object_uuids
        .len()
        .checked_add(transition.additions_external_references.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let removals = transition
        .removals_object_uuids
        .len()
        .checked_add(transition.removals_external_references.len())
        .and_then(|value| value.checked_add(transition.removals_data_reference_owners.len()))
        .and_then(|value| {
            value.checked_add(usize::from(transition.removal_data_metadata_map.is_some()))
        })
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let total = additions
        .checked_add(removals)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if total == 0 {
        return Err(RewriteError::invalid(InvalidReason::RemovalNotFound));
    }
    if total > options.max_additions {
        return Err(RewriteError::limited(RewriteLimit::Additions {
            observed: total,
            maximum: options.max_additions,
        }));
    }

    let additions_batch = transition.additions();
    validate_batch(additions_batch, options)?;
    if removals != 0 {
        validate_removal_batch(transition.removals(), options)?;
    }
    if transition.expected_last_object_identifier == 0
        || transition.new_last_object_identifier <= transition.expected_last_object_identifier
    {
        return Err(RewriteError::invalid(
            InvalidReason::LastIdentifierNotIncreasing,
        ));
    }
    if transition
        .removal_data_metadata_map
        .is_some_and(|removal| removal.object_identifier == 0)
    {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    Ok(())
}

pub(super) fn validate_combined_batch_duplicates(
    transition: CombinedBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    validate_batch_duplicates(transition.additions(), budget)?;
    if !transition.removals_object_uuids.is_empty()
        || !transition.removals_external_references.is_empty()
        || !transition.removals_data_reference_owners.is_empty()
        || transition.removal_data_metadata_map.is_some()
    {
        validate_removal_batch_duplicates(transition.removals(), budget)?;
    }

    for addition in transition.additions_object_uuids.iter().copied() {
        for removal in transition.removals_object_uuids.iter().copied() {
            budget.work(1)?;
            if addition.component == removal.component
                && addition.object_identifier == removal.object_identifier
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateAddition));
            }
            if addition.uuid == removal.expected_uuid {
                return Err(RewriteError::invalid(InvalidReason::ExistingUuidCollision));
            }
        }
    }
    for addition in transition.additions_external_references.iter().copied() {
        for removal in transition.removals_external_references.iter().copied() {
            budget.work(1)?;
            if addition.source != removal.source
                || addition.target != removal.target
                || addition.object_identifier != removal.object_identifier
            {
                continue;
            }
            // An exact edge replacement is valid only when the old edge is
            // the selected removal.  Equal old/new weakness would be a
            // no-op and should not silently duplicate the edge.
            if addition.is_weak == removal.expected_is_weak {
                return Err(RewriteError::invalid(InvalidReason::DuplicateAddition));
            }
        }
    }
    Ok(())
}

fn combined_transition_selector_count(
    transition: CombinedBatch<'_>,
) -> Result<usize, RewriteError> {
    transition
        .additions_object_uuids
        .len()
        .checked_add(transition.additions_external_references.len())
        .and_then(|value| value.checked_add(transition.removals_object_uuids.len()))
        .and_then(|value| value.checked_add(transition.removals_external_references.len()))
        .and_then(|value| value.checked_add(transition.removals_data_reference_owners.len()))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

fn combined_transition_selector_at<'source>(
    transition: CombinedBatch<'source>,
    index: usize,
) -> ComponentSelector<'source> {
    let mut offset = index;
    if offset < transition.additions_object_uuids.len() {
        return transition.additions_object_uuids[offset].component;
    }
    offset -= transition.additions_object_uuids.len();
    if offset < transition.additions_external_references.len() {
        return transition.additions_external_references[offset].source;
    }
    offset -= transition.additions_external_references.len();
    if offset < transition.removals_object_uuids.len() {
        return transition.removals_object_uuids[offset].component;
    }
    offset -= transition.removals_object_uuids.len();
    if offset < transition.removals_external_references.len() {
        return transition.removals_external_references[offset].source;
    }
    transition.removals_data_reference_owners
        [offset - transition.removals_external_references.len()]
    .component
}

pub(super) fn validate_combined_transition_selector_coverage(
    transition: CombinedBatch<'_>,
    save_tokens: SaveTokenBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let count = combined_transition_selector_count(transition)?;
    for index in 0..count {
        let selector = combined_transition_selector_at(transition, index);
        let mut duplicate = false;
        for prior_index in 0..index {
            let prior = combined_transition_selector_at(transition, prior_index);
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if prior == selector {
                duplicate = true;
                break;
            }
        }
        if duplicate {
            continue;
        }
        let mut found = false;
        for candidate in save_tokens.components.iter().copied() {
            budget.work(
                candidate
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if candidate == selector {
                found = true;
                break;
            }
        }
        if !found {
            return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
        }
    }
    // Registry mutations name the component whose metadata record owns the
    // changed UUID or external-reference edge.  A package transaction may
    // also change other native components (including the target of such an
    // edge), and those components still need their save tokens advanced.
    // Therefore mutation-source coverage is required above, while additional
    // token-only selectors are valid here.  Duplicate token selectors remain
    // rejected by `validate_save_token_selector_duplicates`.
    Ok(())
}

/// Require every current component touched by a removal to receive the token
/// update. Extra token-only selectors are permitted for native members changed
/// by the same package transaction. The check is done on the borrowed selector
/// sets without allocating a second ownership index.
pub(super) fn validate_combined_selector_coverage(
    removals: RemovalBatch<'_>,
    save_tokens: SaveTokenBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let removal_count = mutation_selector_count(removals)?;
    for index in 0..removal_count {
        let selector = mutation_selector_at(removals, index);
        let mut duplicate = false;
        for prior_index in 0..index {
            let prior = mutation_selector_at(removals, prior_index);
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if prior == selector {
                duplicate = true;
                break;
            }
        }
        if duplicate {
            continue;
        }
        let mut found = false;
        for candidate in save_tokens.components.iter().copied() {
            budget.work(
                candidate
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if candidate == selector {
                found = true;
                break;
            }
        }
        if !found {
            return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
        }
    }
    Ok(())
}

fn mutation_selector_count(batch: RemovalBatch<'_>) -> Result<usize, RewriteError> {
    batch
        .object_uuids
        .len()
        .checked_add(batch.external_references.len())
        .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

fn mutation_selector_at<'source>(
    batch: RemovalBatch<'source>,
    index: usize,
) -> ComponentSelector<'source> {
    if index < batch.object_uuids.len() {
        return batch.object_uuids[index].component;
    }
    let shifted = index - batch.object_uuids.len();
    if shifted < batch.external_references.len() {
        return batch.external_references[shifted].source;
    }
    batch.data_reference_owners[shifted - batch.external_references.len()].component
}
