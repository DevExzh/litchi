use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, FormulaContext, FormulaWriteContext,
    FormulaWriteOwnerUid, InvalidReason, malformed, size_of, validate_owner_entries,
};

/// One privately resolved external formula owner. Registries passed to the
/// planner must be strictly UID-sorted and contain no duplicate UID.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ResolvedFormulaWriteOwner {
    pub(super) uid: FormulaWriteOwnerUid,
    pub(super) internal_owner: u32,
    pub(super) rows: u32,
    pub(super) columns: u32,
}

impl ResolvedFormulaWriteOwner {
    #[must_use]
    pub const fn new(
        uid: FormulaWriteOwnerUid,
        internal_owner: u32,
        rows: u32,
        columns: u32,
    ) -> Self {
        Self {
            uid,
            internal_owner,
            rows,
            columns,
        }
    }

    #[must_use]
    pub const fn internal_owner(self) -> u32 {
        self.internal_owner
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaReadRegistryRequirements {
    owners: usize,
    retained_elements: usize,
    retained_bytes: usize,
    work: usize,
    allocations: usize,
}

impl FormulaReadRegistryRequirements {
    #[must_use]
    pub const fn owners(self) -> usize {
        self.owners
    }
    /// Total elements retained across the owner and internal-order vectors.
    #[must_use]
    pub const fn retained_elements(self) -> usize {
        self.retained_elements
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
    #[must_use]
    pub const fn work(self) -> usize {
        self.work
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

#[derive(Debug)]
pub struct FormulaReadRegistryPlan<'source> {
    owners: &'source [ResolvedFormulaWriteOwner],
    internal_order: &'source [usize],
    requirements: FormulaReadRegistryRequirements,
}

impl FormulaReadRegistryPlan<'_> {
    #[must_use]
    pub const fn requirements(&self) -> FormulaReadRegistryRequirements {
        self.requirements
    }
}

pub struct ResolvedFormulaReadRegistry {
    pub(super) owners: Vec<ResolvedFormulaWriteOwner>,
    internal_order: Vec<usize>,
    requirements: FormulaReadRegistryRequirements,
}

impl ResolvedFormulaReadRegistry {
    #[must_use]
    pub const fn requirements(&self) -> FormulaReadRegistryRequirements {
        self.requirements
    }
}

pub fn plan_resolved_formula_read_registry<'source>(
    owners: &'source [ResolvedFormulaWriteOwner],
    internal_order: &'source [usize],
    options: DecodeOptions,
) -> Result<FormulaReadRegistryPlan<'source>, DecodeError> {
    validate_owner_entries(owners.len().max(internal_order.len()), options)?;
    if owners.len() != internal_order.len() {
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    }
    let retained_elements = owners
        .len()
        .checked_add(internal_order.len())
        .ok_or_else(malformed)?;
    let retained_bytes = owners
        .len()
        .checked_mul(size_of::<ResolvedFormulaWriteOwner>())
        .and_then(|value| {
            internal_order
                .len()
                .checked_mul(size_of::<usize>())
                .and_then(|right| value.checked_add(right))
        })
        .ok_or_else(malformed)?;
    // Two validation scans in planning plus two retained-slice copies during
    // execution; callers authorize the composed plan+execute operation once.
    let work = owners.len().checked_mul(4).ok_or_else(malformed)?;
    if work > options.max_work {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: work,
            maximum: options.max_work,
        }));
    }
    if retained_bytes > options.max_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: retained_bytes,
            maximum: options.max_bytes,
        }));
    }
    let mut previous_uid = None;
    for owner in owners {
        if owner.uid == FormulaWriteOwnerUid::from_halves(0, 0)
            || owner.internal_owner == 0
            || owner.rows == 0
            || owner.columns == 0
            || previous_uid.is_some_and(|uid| uid >= owner.uid)
        {
            return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
        }
        previous_uid = Some(owner.uid);
    }
    let mut previous_internal = None;
    for index in internal_order.iter().copied() {
        let owner = owners
            .get(index)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
        if previous_internal.is_some_and(|value| value >= owner.internal_owner) {
            return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
        }
        previous_internal = Some(owner.internal_owner);
    }
    Ok(FormulaReadRegistryPlan {
        owners,
        internal_order,
        requirements: FormulaReadRegistryRequirements {
            owners: owners.len(),
            retained_elements,
            retained_bytes,
            work,
            allocations: usize::from(!owners.is_empty()) * 2,
        },
    })
}

pub fn execute_resolved_formula_read_registry_plan(
    plan: FormulaReadRegistryPlan<'_>,
    options: DecodeOptions,
) -> Result<ResolvedFormulaReadRegistry, DecodeError> {
    validate_owner_entries(plan.owners.len().max(plan.internal_order.len()), options)?;
    if plan.requirements.retained_bytes > options.max_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: plan.requirements.retained_bytes,
            maximum: options.max_bytes,
        }));
    }
    if plan.requirements.work > options.max_work {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: plan.requirements.work,
            maximum: options.max_work,
        }));
    }
    let mut owners = Vec::new();
    let mut internal_order = Vec::new();
    owners
        .try_reserve_exact(plan.owners.len())
        .map_err(|_error| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: plan.owners.len(),
            })
        })?;
    internal_order
        .try_reserve_exact(plan.internal_order.len())
        .map_err(|_error| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: plan.internal_order.len(),
            })
        })?;
    if owners.capacity() != plan.owners.len()
        || internal_order.capacity() != plan.internal_order.len()
    {
        return Err(DecodeError::limited(DecodeLimit::Allocation {
            requested: owners.capacity().max(internal_order.capacity()),
        }));
    }
    owners.extend_from_slice(plan.owners);
    internal_order.extend_from_slice(plan.internal_order);
    Ok(ResolvedFormulaReadRegistry {
        owners,
        internal_order,
        requirements: plan.requirements,
    })
}

pub(super) struct ReadResolution<'owners> {
    pub(super) context: FormulaWriteContext,
    pub(super) registry: &'owners ResolvedFormulaReadRegistry,
}

impl ReadResolution<'_> {
    pub(super) const fn local_context(&self) -> FormulaContext {
        FormulaContext::new(
            self.context.internal_owner,
            self.context.host_row,
            self.context.host_column,
            self.context.rows,
            self.context.columns,
        )
    }
}

pub(super) fn validate_read_resolution<'registry>(
    context: FormulaWriteContext,
    registry: &'registry ResolvedFormulaReadRegistry,
    budget: &mut Budget,
) -> Result<ReadResolution<'registry>, DecodeError> {
    validate_owner_entries(
        registry.owners.len().max(registry.internal_order.len()),
        budget.options,
    )?;
    if context.internal_owner == 0
        || context.rows == 0
        || context.columns == 0
        || context.host_row >= context.rows
        || context.host_column >= context.columns
    {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    let local = registry_owner_by_internal(registry, context.internal_owner, budget)?;
    if local.rows != context.rows || local.columns != context.columns {
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    }
    Ok(ReadResolution { context, registry })
}

fn registry_owner_by_internal(
    registry: &ResolvedFormulaReadRegistry,
    internal_owner: u32,
    budget: &mut Budget,
) -> Result<ResolvedFormulaWriteOwner, DecodeError> {
    let mut left = 0usize;
    let mut right = registry.internal_order.len();
    while left < right {
        let middle = left + (right - left) / 2;
        budget.one_time_work(1)?;
        let index = registry.internal_order[middle];
        let owner = registry.owners[index];
        match owner.internal_owner.cmp(&internal_owner) {
            core::cmp::Ordering::Less => left = middle + 1,
            core::cmp::Ordering::Greater => right = middle,
            core::cmp::Ordering::Equal => return Ok(owner),
        }
    }
    Err(DecodeError::invalid(InvalidReason::ExternalOwner))
}
