use super::{
    Budget, ComponentSelector, InvalidReason, RemovalBatch, RewriteError, RewriteLimit,
    RewriteOptions, SelectorCount, UuidBits, validate_selector, zeroed_vec,
};

#[derive(Default, Clone, Copy)]
pub(super) struct RemovalMatchCount {
    pub(super) current: usize,
}

pub(super) struct RemovalScanState {
    pub(super) selectors: Vec<SelectorCount>,
    pub(super) objects: Vec<RemovalMatchCount>,
    pub(super) externals: Vec<RemovalMatchCount>,
    pub(super) data_owners: Vec<RemovalMatchCount>,
    pub(super) data_metadata_map: Option<RemovalMatchCount>,
}

impl RemovalScanState {
    pub(super) fn new(batch: RemovalBatch<'_>, budget: &mut Budget) -> Result<Self, RewriteError> {
        let selector_count = batch
            .object_uuids
            .len()
            .checked_add(
                batch
                    .external_references
                    .len()
                    .checked_mul(2)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )
            .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        Ok(Self {
            selectors: zeroed_vec(selector_count, budget)?,
            objects: zeroed_vec(batch.object_uuids.len(), budget)?,
            externals: zeroed_vec(batch.external_references.len(), budget)?,
            data_owners: zeroed_vec(batch.data_reference_owners.len(), budget)?,
            data_metadata_map: if batch.data_metadata_map.is_some() {
                Some(RemovalMatchCount::default())
            } else {
                None
            },
        })
    }

    pub(super) fn validate_source(&self) -> Result<(), RewriteError> {
        if self
            .selectors
            .iter()
            .any(|count| count.identifier != 1 || count.locator != 1 || count.exact != 1)
        {
            return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
        }
        if self
            .objects
            .iter()
            .chain(self.externals.iter())
            .chain(self.data_owners.iter())
            .any(|count| count.current == 0)
        {
            return Err(RewriteError::invalid(InvalidReason::RemovalNotFound));
        }
        if self
            .objects
            .iter()
            .chain(self.externals.iter())
            .chain(self.data_owners.iter())
            .any(|count| count.current != 1)
        {
            return Err(RewriteError::invalid(InvalidReason::DuplicateRemoval));
        }
        if let Some(map) = self.data_metadata_map {
            if map.current == 0 {
                return Err(RewriteError::invalid(InvalidReason::RemovalNotFound));
            }
            if map.current != 1 {
                return Err(RewriteError::invalid(InvalidReason::DuplicateRemoval));
            }
        }
        Ok(())
    }

    pub(super) fn validate_candidate(&self) -> Result<(), RewriteError> {
        if self
            .selectors
            .iter()
            .any(|count| count.identifier != 1 || count.locator != 1 || count.exact != 1)
            || self
                .objects
                .iter()
                .chain(self.externals.iter())
                .chain(self.data_owners.iter())
                .any(|count| count.current != 0)
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        if self.data_metadata_map.is_some_and(|map| map.current != 0) {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        Ok(())
    }
}

pub(super) fn validate_removal_batch(
    batch: RemovalBatch<'_>,
    options: RewriteOptions,
) -> Result<(), RewriteError> {
    let removals = batch
        .object_uuids
        .len()
        .checked_add(batch.external_references.len())
        .and_then(|count| count.checked_add(batch.data_reference_owners.len()))
        .and_then(|count| count.checked_add(usize::from(batch.data_metadata_map.is_some())))
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if removals == 0 && batch.new_last_object_identifier.is_none() {
        return Err(RewriteError::invalid(InvalidReason::RemovalNotFound));
    }
    if removals > options.max_additions {
        return Err(RewriteError::limited(RewriteLimit::Additions {
            observed: removals,
            maximum: options.max_additions,
        }));
    }
    if batch.expected_last_object_identifier == 0 {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    if let Some(identifier) = batch.new_last_object_identifier {
        if identifier == 0 {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        if identifier > batch.expected_last_object_identifier {
            return Err(RewriteError::invalid(
                InvalidReason::LastIdentifierNotIncreasing,
            ));
        }
    }
    if batch
        .data_metadata_map
        .is_some_and(|removal| removal.object_identifier == 0)
    {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    for removal in batch.object_uuids.iter() {
        validate_selector(removal.component)?;
        if removal.object_identifier == 0 || removal.expected_uuid == UuidBits::new(0, 0) {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
    }
    for removal in batch.external_references.iter() {
        validate_selector(removal.source)?;
        validate_selector(removal.target)?;
        if removal.object_identifier == 0 {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
    }
    for removal in batch.data_reference_owners.iter() {
        validate_selector(removal.component)?;
        if removal.data_identifier == 0
            || removal.object_identifier == 0
            || removal.expected_count == 0
        {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
    }
    Ok(())
}

/// Check duplicate removal requests under the same operation budget as the
/// wire scan.  Batch validation used to perform these quadratic comparisons
/// before a `Budget` existed, which made a hostile request able to spend
/// unmetered work even when the source itself was small.
pub(super) fn validate_removal_batch_duplicates(
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, removal) in batch.object_uuids.iter().enumerate() {
        for prior in batch.object_uuids[..index].iter() {
            budget.work(1)?;
            if prior.object_identifier == removal.object_identifier
                || prior.expected_uuid == removal.expected_uuid
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateRemoval));
            }
        }
    }
    for (index, removal) in batch.external_references.iter().enumerate() {
        for prior in batch.external_references[..index].iter() {
            budget.work(1)?;
            if prior.source == removal.source
                && prior.target == removal.target
                && prior.object_identifier == removal.object_identifier
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateRemoval));
            }
        }
    }
    for (index, removal) in batch.data_reference_owners.iter().enumerate() {
        for prior in batch.data_reference_owners[..index].iter() {
            budget.work(1)?;
            if prior.component == removal.component
                && prior.data_identifier == removal.data_identifier
                && prior.object_identifier == removal.object_identifier
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateRemoval));
            }
        }
    }
    Ok(())
}

pub(super) fn removal_selector_count(batch: RemovalBatch<'_>) -> usize {
    batch.object_uuids.len()
        + batch.external_references.len() * 2
        + batch.data_reference_owners.len()
}

pub(super) fn removal_selector_at<'source>(
    batch: RemovalBatch<'source>,
    index: usize,
) -> ComponentSelector<'source> {
    if index < batch.object_uuids.len() {
        return batch.object_uuids[index].component;
    }
    let shifted = index - batch.object_uuids.len();
    let external_selectors = batch.external_references.len() * 2;
    if shifted >= external_selectors {
        return batch.data_reference_owners[shifted - external_selectors].component;
    }
    let removal = batch.external_references[shifted / 2];
    if shifted % 2 == 0 {
        removal.source
    } else {
        removal.target
    }
}

pub(super) fn removal_contains_object(
    batch: RemovalBatch<'_>,
    object_identifier: u64,
    budget: &mut Budget,
) -> Result<bool, RewriteError> {
    let mut found = false;
    for removal in batch.object_uuids.iter() {
        budget.work(1)?;
        found |= removal.object_identifier == object_identifier;
    }
    for removal in batch.external_references.iter() {
        budget.work(1)?;
        found |= removal.object_identifier == object_identifier;
    }
    for removal in batch.data_reference_owners.iter() {
        budget.work(1)?;
        found |= removal.object_identifier == object_identifier;
    }
    Ok(found)
}

pub(super) fn removal_contains_data_identifier(
    batch: RemovalBatch<'_>,
    data_identifier: u64,
    budget: &mut Budget,
) -> Result<bool, RewriteError> {
    let mut found = false;
    for removal in batch.data_reference_owners.iter() {
        budget.work(1)?;
        found |= removal.data_identifier == data_identifier;
    }
    Ok(found)
}

pub(super) fn removed_uuid_contains_object(
    batch: RemovalBatch<'_>,
    object_identifier: u64,
    budget: &mut Budget,
) -> Result<bool, RewriteError> {
    let mut found = false;
    for removal in batch.object_uuids.iter() {
        budget.work(1)?;
        found |= removal.object_identifier == object_identifier;
    }
    Ok(found)
}
