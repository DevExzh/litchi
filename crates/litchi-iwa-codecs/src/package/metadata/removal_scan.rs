use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    Budget, ExternalReferenceAddition, Field, InvalidReason, RemovalBatch, RemovalScanState,
    RewriteError, canonical_bool, checked_add, component_header, decode_data_owner,
    decode_external_reference, decode_object_uuid, next_field, removal_contains_data_identifier,
    removal_contains_object, removal_selector_at, removal_selector_count,
    removed_uuid_contains_object, set_once, take_varint,
};

pub(super) fn scan_removal_metadata(
    source: &[u8],
    batch: RemovalBatch<'_>,
    state: &mut RemovalScanState,
    budget: &mut Budget,
    candidate: bool,
) -> Result<(), RewriteError> {
    scan_removal_metadata_with_replacements(source, batch, state, budget, candidate, &[])
}

pub(super) fn scan_removal_metadata_with_replacements(
    source: &[u8],
    batch: RemovalBatch<'_>,
    state: &mut RemovalScanState,
    budget: &mut Budget,
    candidate: bool,
    replacement_additions: &[ExternalReferenceAddition<'_>],
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut last = None;
    let mut data_metadata_map_seen = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => set_once(&mut last, field.varint()?)?,
            3 | 11 => scan_removal_component(
                field.bytes()?,
                field.number == 3,
                batch,
                state,
                budget,
                candidate,
                replacement_additions,
                2,
            )?,
            10 => {
                if data_metadata_map_seen {
                    return Err(RewriteError::invalid(InvalidReason::MalformedWire));
                }
                data_metadata_map_seen = true;
                scan_root_data_metadata_map(field.bytes()?, batch, state, budget, candidate, 2)?;
            },
            _ => {},
        }
    }
    if last != Some(batch.expected_last_object_identifier) {
        return Err(RewriteError::invalid(if candidate {
            InvalidReason::Verification
        } else {
            InvalidReason::LastIdentifierMismatch
        }));
    }
    budget.message(source, 1)?;
    let view: projection::PackageMetadataArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier()
        || view.last_object_identifier != batch.expected_last_object_identifier
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(())
}

#[derive(Clone, Copy)]
pub(super) struct RootDataMetadataMapReference {
    pub(super) identifier: u64,
    pub(super) unknown_fields: bool,
}

/// Decode the root `TSP.Reference` while keeping the source bytes as the
/// writer's authority.  Known fields are singular and canonical; unknown
/// fields (including balanced groups and relaxed unknown scalar framing) are
/// intentionally only observed so that an untouched reference can be copied
/// byte-for-byte.
pub(super) fn decode_root_data_metadata_map(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<RootDataMetadataMapReference, RewriteError> {
    budget.reference()?;
    budget.message(source, depth)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => {
                // `deprecated_type` is an int32 scalar.  The wire parser
                // already enforces canonical varint framing and u64 overflow;
                // the bit pattern is intentionally retained as an opaque
                // signed value because it is not part of the ownership key.
                set_once(&mut deprecated_type, field.varint()?)?;
            },
            3 => {
                set_once(
                    &mut deprecated_is_external,
                    canonical_bool(field.varint()?)?,
                )?;
            },
            _ => unknown_fields = true,
        }
    }
    Ok(RootDataMetadataMapReference {
        identifier: identifier
            .filter(|value| *value != 0)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?,
        unknown_fields,
    })
}

pub(super) fn root_data_metadata_map_selected(
    source: &[u8],
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<bool, RewriteError> {
    let reference = decode_root_data_metadata_map(source, budget, depth)?;
    Ok(batch
        .data_metadata_map
        .is_some_and(|removal| removal.object_identifier == reference.identifier))
}

fn scan_root_data_metadata_map(
    source: &[u8],
    batch: RemovalBatch<'_>,
    state: &mut RemovalScanState,
    budget: &mut Budget,
    candidate: bool,
    depth: u32,
) -> Result<(), RewriteError> {
    let reference = decode_root_data_metadata_map(source, budget, depth)?;
    let selected = batch
        .data_metadata_map
        .is_some_and(|removal| removal.object_identifier == reference.identifier);
    let object_collision = removal_contains_object(batch, reference.identifier, budget)?;
    let data_collision = removal_contains_data_identifier(batch, reference.identifier, budget)?;

    // A root map reference is an object edge, not a component/data owner.  A
    // caller must authorize its removal explicitly; silently deleting an
    // object or data record while this edge survives would leave a dangling
    // registry.  Numeric collisions across object/data namespaces are also
    // rejected, even when the root edge itself was selected.
    if data_collision {
        return Err(RewriteError::invalid(InvalidReason::CrossComponentRemoval));
    }
    if candidate && selected {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }
    if object_collision && !selected {
        return Err(RewriteError::invalid(if candidate {
            InvalidReason::Verification
        } else {
            InvalidReason::CrossComponentRemoval
        }));
    }
    if selected {
        if reference.unknown_fields {
            return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
        }
        state.data_metadata_map = state
            .data_metadata_map
            .map(|mut count| {
                count.current = checked_add(count.current, 1)?;
                Ok(count)
            })
            .transpose()?;
    }
    Ok(())
}

fn scan_removal_component(
    source: &[u8],
    current: bool,
    batch: RemovalBatch<'_>,
    state: &mut RemovalScanState,
    budget: &mut Budget,
    candidate: bool,
    replacement_additions: &[ExternalReferenceAddition<'_>],
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    let (identifier, locator) = component_header(source, budget, depth)?;
    budget.message(source, depth)?;
    if current {
        for index in 0..removal_selector_count(batch) {
            budget.work(1)?;
            let selector = removal_selector_at(batch, index);
            let count = &mut state.selectors[index];
            if identifier == selector.identifier {
                count.identifier = checked_add(count.identifier, 1)?;
            }
            if locator == selector.locator {
                count.locator = checked_add(count.locator, 1)?;
            }
            if identifier == selector.identifier && locator == selector.locator {
                count.exact = checked_add(count.exact, 1)?;
            }
        }
    }
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 | 18 => {
                let reference = decode_external_reference(field.bytes()?, budget, child_depth)?;
                let deleted_object = reference.object.map_or(Ok(false), |object| {
                    removed_uuid_contains_object(batch, object, budget)
                })?;
                let mut authorized = false;
                for (index, removal) in batch.external_references.iter().enumerate() {
                    budget.work(1)?;
                    if reference.object != Some(removal.object_identifier) {
                        continue;
                    }
                    let selected = current
                        && field.number == 6
                        && identifier == removal.source.identifier
                        && locator == removal.source.locator
                        && reference.target == removal.target.identifier;
                    if !selected {
                        // External-only ownership changes may leave another
                        // component pointing at the same retained object. If
                        // the object UUID is also removed, the global
                        // `deleted_object` check below still fails closed on
                        // every unauthorized occurrence.
                        continue;
                    }
                    if reference.is_weak != removal.expected_is_weak {
                        let mut replaced = false;
                        if candidate {
                            for addition in replacement_additions {
                                budget.work(1)?;
                                if addition.source == removal.source
                                    && addition.target == removal.target
                                    && addition.object_identifier == removal.object_identifier
                                    && addition.is_weak == reference.is_weak
                                {
                                    replaced = true;
                                    break;
                                }
                            }
                        }
                        if replaced {
                            continue;
                        }
                        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
                    }
                    if reference.unknown_fields {
                        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
                    }
                    authorized = true;
                    state.externals[index].current =
                        checked_add(state.externals[index].current, 1)?;
                }
                if deleted_object && !authorized {
                    return Err(RewriteError::invalid(if !current || field.number == 18 {
                        InvalidReason::VersionedRemoval
                    } else {
                        InvalidReason::CrossComponentRemoval
                    }));
                }
            },
            7 => scan_data_reference_removals(
                field.bytes()?,
                identifier,
                locator,
                current,
                batch,
                state,
                budget,
                child_depth,
            )?,
            11 => {
                let entry = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                for (index, removal) in batch.object_uuids.iter().enumerate() {
                    budget.work(1)?;
                    let selected = entry.object == removal.object_identifier
                        || entry.uuid == removal.expected_uuid;
                    if !selected {
                        continue;
                    }
                    let full = current
                        && identifier == removal.component.identifier
                        && locator == removal.component.locator
                        && entry.object == removal.object_identifier
                        && entry.uuid == removal.expected_uuid;
                    if !full {
                        return Err(RewriteError::invalid(if !current {
                            InvalidReason::VersionedRemoval
                        } else if entry.object == removal.object_identifier
                            || entry.uuid == removal.expected_uuid
                        {
                            InvalidReason::CrossComponentRemoval
                        } else {
                            InvalidReason::RemovalMismatch
                        }));
                    }
                    if entry.unknown_fields {
                        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
                    }
                    state.objects[index].current = checked_add(state.objects[index].current, 1)?;
                }
            },
            20 => scan_ambiguous_ids(field, batch, budget)?,
            _ => {},
        }
    }
    if candidate {
        // Candidate scans use the same global collision rules; exact selected
        // records must simply no longer occur.
    }
    Ok(())
}

fn scan_data_reference_removals(
    source: &[u8],
    component: u64,
    locator: &str,
    current: bool,
    batch: RemovalBatch<'_>,
    state: &mut RemovalScanState,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.reference()?;
    budget.message(source, depth)?;
    let mut data_identifier = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut data_identifier, field.varint()?)?,
            2 => {},
            _ => unknown_fields = true,
        }
    }
    let data_identifier = data_identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut selected_owners = 0usize;
    let mut surviving_owners = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 2 {
            continue;
        }
        let (object, count, owner_unknown_fields) =
            decode_data_owner(field.bytes()?, budget, child_depth)?;
        let deleted_object = removed_uuid_contains_object(batch, object, budget)?;
        let mut authorized = false;
        for (index, removal) in batch.data_reference_owners.iter().enumerate() {
            budget.work(1)?;
            if object != removal.object_identifier {
                continue;
            }
            let full = current
                && component == removal.component.identifier
                && locator == removal.component.locator
                && data_identifier == removal.data_identifier;
            if !full {
                return Err(RewriteError::invalid(if !current {
                    InvalidReason::VersionedRemoval
                } else {
                    InvalidReason::CrossComponentRemoval
                }));
            }
            if count != removal.expected_count {
                return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
            }
            if owner_unknown_fields {
                return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
            }
            authorized = true;
            selected_owners = checked_add(selected_owners, 1)?;
            state.data_owners[index].current = checked_add(state.data_owners[index].current, 1)?;
        }
        if !authorized {
            surviving_owners = checked_add(surviving_owners, 1)?;
        }
        if deleted_object && !authorized {
            return Err(RewriteError::invalid(if !current {
                InvalidReason::VersionedRemoval
            } else {
                InvalidReason::CrossComponentRemoval
            }));
        }
    }
    if selected_owners != 0 && surviving_owners == 0 && unknown_fields {
        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
    }
    Ok(())
}

fn scan_ambiguous_ids(
    field: Field<'_>,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    match field.wire {
        0 => {
            budget.reference()?;
            let identifier = field.varint()?;
            if removal_contains_object(batch, identifier, budget)? {
                Err(RewriteError::invalid(InvalidReason::CrossComponentRemoval))
            } else {
                Ok(())
            }
        },
        2 => {
            let mut packed = field.bytes()?;
            while !packed.is_empty() {
                budget.reference()?;
                let identifier = take_varint(&mut packed)?;
                if removal_contains_object(batch, identifier, budget)? {
                    return Err(RewriteError::invalid(InvalidReason::CrossComponentRemoval));
                }
            }
            Ok(())
        },
        _ => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
    }
}
