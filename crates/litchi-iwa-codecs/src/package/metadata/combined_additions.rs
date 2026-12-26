use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    AdditionSaveTokenBatch, AdditionSaveTokenScanState, Batch, Budget, CombinedSaveTokenBatch,
    ExternalReference, Field, InvalidReason, ObjectUuid, RemovalBatch, RemovalSaveTokenBatch,
    RemovalScanState, RewriteError, SaveTokenScanMode, SaveTokenScanState, ScanMode, ScanState,
    append_external, append_object_uuid, charge_combined_component_rewrite, checked_add,
    checked_append, checked_put_key, checked_put_varint, checked_put_varint_field,
    combined_component_size, component_append_len, component_header, component_selector,
    decode_external_reference, decode_object_uuid, length_delimited_field_len, next_field,
    precharge_external, precharge_object_uuid, rewrite_combined_component_payload,
    root_data_metadata_map_selected, scan_removal_metadata, scan_save_token_metadata, selector_at,
    selector_count, set_once, strict_utf8, varint_field_len,
};

/// Addition scan used by the combined transition.  It is equivalent to the
/// normal addition scan except that an existing object/reference is allowed
/// when the same source record is selected for removal in this transaction.
/// This is what makes an external-edge weakness transition one atomic
/// operation instead of an impossible add-before-remove collision.
pub(super) fn scan_combined_addition_save_token_metadata(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    removals: RemovalBatch<'_>,
    mode: ScanMode,
    state: &mut AdditionSaveTokenScanState,
    expected: Option<(u64, u64)>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => set_once(&mut state.save_tokens.last, field.varint()?)?,
            3 | 11 => scan_combined_addition_save_token_component(
                field.bytes()?,
                field.number == 3,
                batch,
                removals,
                mode,
                state,
                expected.map(|(_, token)| token),
                budget,
                2,
            )?,
            8 => {
                let value = field.varint()?;
                if state.save_tokens.root_token.replace(value).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
    }

    let expected_last = expected.map_or(
        batch.additions.expected_last_object_identifier,
        |(last, _)| last,
    );
    if state.save_tokens.last != Some(expected_last) {
        return Err(RewriteError::invalid(match mode {
            ScanMode::Source => InvalidReason::LastIdentifierMismatch,
            ScanMode::Verification => InvalidReason::Verification,
        }));
    }
    let view: projection::PackageMetadataArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier()
        || view.last_object_identifier != expected_last
        || view.save_token != state.save_tokens.root_token
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    if let Some((_, expected_token)) = expected {
        if state.save_tokens.root_token != Some(expected_token) {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    Ok(())
}

fn scan_combined_addition_save_token_component(
    source: &[u8],
    current: bool,
    batch: AdditionSaveTokenBatch<'_>,
    removals: RemovalBatch<'_>,
    mode: ScanMode,
    state: &mut AdditionSaveTokenScanState,
    expected_token: Option<u64>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    budget.message(source, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut token = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred_locator, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            12 => {
                let value = field.varint()?;
                if token.replace(value).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let preferred_locator =
        preferred_locator.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let effective_locator = locator.unwrap_or(preferred_locator);
    let view: projection::ComponentInfoArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_identifier()
        || !view.has_preferred_locator()
        || view.identifier != identifier
        || view.preferred_locator != preferred_locator
        || view.locator != locator
        || view.save_token != token
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }

    if current {
        for index in 0..selector_count(batch.additions) {
            budget.work(1)?;
            let selector = selector_at(batch.additions, index);
            let count = &mut state.additions.selectors[index];
            if identifier == selector.identifier {
                count.identifier = count
                    .identifier
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if effective_locator == selector.locator {
                count.locator = count
                    .locator
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if identifier == selector.identifier && effective_locator == selector.locator {
                count.exact = count
                    .exact
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
        }
        for (index, selector) in batch.save_tokens.components.iter().copied().enumerate() {
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            let matched = &mut state.save_tokens.selectors[index];
            if identifier == selector.identifier {
                matched.identifier = matched
                    .identifier
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if effective_locator == selector.locator {
                matched.locator = matched
                    .locator
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if identifier == selector.identifier && effective_locator == selector.locator {
                matched.exact = matched
                    .exact
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
                matched.token = token;
                if matches!(mode, ScanMode::Verification) && token != expected_token {
                    return Err(RewriteError::invalid(InvalidReason::Verification));
                }
            }
        }
    }

    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 | 18 => {
                let reference = decode_external_reference(field.bytes()?, budget, child_depth)?;
                scan_combined_external_collision(
                    identifier,
                    effective_locator,
                    reference,
                    batch.additions,
                    removals,
                    current,
                    mode,
                    &mut state.additions,
                    budget,
                )?;
            },
            11 => {
                let entry = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                scan_combined_object_collision(
                    identifier,
                    effective_locator,
                    entry,
                    batch.additions,
                    removals,
                    current,
                    mode,
                    &mut state.additions,
                    budget,
                )?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn scan_combined_object_collision(
    component: u64,
    locator: &str,
    entry: ObjectUuid,
    batch: Batch<'_>,
    removals: RemovalBatch<'_>,
    current: bool,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, addition) in batch.object_uuids.iter().enumerate() {
        budget.work(1)?;
        let id_match = entry.object == addition.object_identifier;
        let uuid_match = entry.uuid == addition.uuid;
        if !id_match && !uuid_match {
            continue;
        }
        let selected_removal = current
            && removals.object_uuids.iter().any(|removal| {
                removal.component.identifier == component
                    && removal.component.locator == locator
                    && removal.object_identifier == entry.object
                    && removal.expected_uuid == entry.uuid
            });
        match mode {
            ScanMode::Source if selected_removal => continue,
            ScanMode::Source => {
                return Err(RewriteError::invalid(if id_match {
                    InvalidReason::ExistingObjectCollision
                } else {
                    InvalidReason::ExistingUuidCollision
                }));
            },
            ScanMode::Verification => {
                if id_match
                    && uuid_match
                    && component == addition.component.identifier
                    && locator == addition.component.locator
                {
                    state.object_matches[index] = state.object_matches[index]
                        .checked_add(1)
                        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
                } else {
                    return Err(RewriteError::invalid(InvalidReason::Verification));
                }
            },
        }
    }
    Ok(())
}

fn scan_combined_external_collision(
    component: u64,
    locator: &str,
    reference: ExternalReference,
    batch: Batch<'_>,
    removals: RemovalBatch<'_>,
    current: bool,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, addition) in batch.external_references.iter().enumerate() {
        budget.work(1)?;
        if component != addition.source.identifier
            || locator != addition.source.locator
            || reference.target != addition.target.identifier
            || reference.object != Some(addition.object_identifier)
        {
            continue;
        }
        let selected_removal = current
            && removals.external_references.iter().any(|removal| {
                removal.source.identifier == component
                    && removal.source.locator == locator
                    && removal.target.identifier == reference.target
                    && removal.target.locator == addition.target.locator
                    && removal.object_identifier == reference.object.unwrap_or(0)
                    && removal.expected_is_weak == reference.is_weak
            });
        if selected_removal {
            continue;
        }
        if reference.is_weak != addition.is_weak {
            return Err(RewriteError::invalid(InvalidReason::ConflictingWeakness));
        }
        match mode {
            ScanMode::Source => {
                return Err(RewriteError::invalid(
                    InvalidReason::ExistingReferenceCollision,
                ));
            },
            ScanMode::Verification => {
                state.external_matches[index] = state.external_matches[index]
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
            },
        }
    }
    Ok(())
}

pub(super) fn combined_addition_removal_output_size(
    source: &[u8],
    batch: CombinedSaveTokenBatch<'_>,
    new_token: u64,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut output = 0usize;
    let mut has_root_token = false;
    let removals = batch.removals();
    let additions = batch.additions();
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
                output = checked_add(
                    output,
                    varint_field_len(1, batch.transition().new_last_object_identifier),
                )?;
            },
            3 => {
                let payload = field.bytes()?;
                let (identifier, locator) = component_header(payload, budget, 2)?;
                let (new_len, changed) = combined_transition_component_size(
                    payload, identifier, locator, batch, new_token, true, budget, 2,
                )?;
                output = checked_add(
                    output,
                    if !changed {
                        field.raw.len()
                    } else {
                        length_delimited_field_len(3, new_len)?
                    },
                )?;
            },
            10 if root_data_metadata_map_selected(field.bytes()?, removals, budget, 2)? => {},
            8 => {
                let _ = field.varint()?;
                if has_root_token {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                has_root_token = true;
                output = checked_add(output, varint_field_len(8, new_token))?;
            },
            _ => output = checked_add(output, field.raw.len())?,
        }
    }
    if !has_root_token {
        output = checked_add(output, varint_field_len(8, new_token))?;
    }
    // `combined_transition_component_size` includes additions only for the
    // current component and `component_append_len` is measured there.  Keep
    // these locals alive to make the ownership transition explicit to the
    // compiler and to avoid accidentally applying additions to versioned
    // field 11 records in a future refactor.
    let _ = additions;
    Ok(output)
}

fn combined_transition_component_size(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: CombinedSaveTokenBatch<'_>,
    new_token: u64,
    current: bool,
    budget: &mut Budget,
    depth: u32,
) -> Result<(usize, bool), RewriteError> {
    let removal_batch = RemovalSaveTokenBatch::new(batch.removals(), batch.save_tokens());
    let (base_size, base_changed) = combined_component_size(
        source,
        component,
        locator,
        removal_batch,
        new_token,
        current,
        budget,
        depth,
    )?;
    if !current {
        return Ok((base_size, base_changed));
    }
    let additions = component_append_len(component, locator, batch.additions())?;
    budget.work(
        batch
            .transition()
            .additions_object_uuids
            .len()
            .checked_add(batch.transition().additions_external_references.len())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    let changed = base_changed || additions != 0;
    let size = base_size
        .checked_add(additions)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    Ok((size, changed))
}

pub(super) fn rewrite_combined_addition_removal_into(
    source: &[u8],
    batch: CombinedSaveTokenBatch<'_>,
    new_token: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let removals = batch.removals();
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
                checked_put_varint_field(output, 1, batch.transition().new_last_object_identifier)?;
            },
            3 => rewrite_combined_addition_removal_component(
                field, batch, new_token, output, budget, 2,
            )?,
            10 if root_data_metadata_map_selected(field.bytes()?, removals, budget, 2)? => {},
            8 => {
                let _ = field.varint()?;
                if has_root_token {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                has_root_token = true;
                checked_put_varint_field(output, 8, new_token)?;
            },
            _ => checked_append(output, field.raw)?,
        }
    }
    if !has_root_token {
        checked_put_varint_field(output, 8, new_token)?;
    }
    Ok(())
}

fn rewrite_combined_addition_removal_component(
    field: Field<'_>,
    batch: CombinedSaveTokenBatch<'_>,
    new_token: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let source = field.bytes()?;
    let (identifier, locator) = component_header(source, budget, depth)?;
    let (size, changed) = combined_transition_component_size(
        source, identifier, locator, batch, new_token, true, budget, depth,
    )?;
    if !changed {
        checked_append(output, field.raw)?;
        return Ok(());
    }
    budget.changed_component()?;
    checked_put_key(output, 3, 2)?;
    checked_put_varint(
        output,
        u64::try_from(size)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    let removal_batch = RemovalSaveTokenBatch::new(batch.removals(), batch.save_tokens());
    rewrite_combined_component_payload(
        source,
        identifier,
        locator,
        removal_batch,
        new_token,
        output,
        budget,
        depth,
    )?;
    append_combined_additions(output, identifier, locator, batch.additions())?;
    Ok(())
}

fn append_combined_additions(
    output: &mut Vec<u8>,
    component: u64,
    locator: &str,
    additions: Batch<'_>,
) -> Result<(), RewriteError> {
    for addition in additions.object_uuids.iter().copied().filter(|addition| {
        addition.component.identifier == component && addition.component.locator == locator
    }) {
        append_object_uuid(output, addition)?;
    }
    for addition in additions
        .external_references
        .iter()
        .copied()
        .filter(|addition| {
            addition.source.identifier == component && addition.source.locator == locator
        })
    {
        append_external(output, addition)?;
    }
    Ok(())
}

pub(super) fn charge_combined_addition_removal_rewrite(
    source: &[u8],
    batch: CombinedSaveTokenBatch<'_>,
    new_token: u64,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let removals = RemovalSaveTokenBatch::new(batch.removals(), batch.save_tokens());
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 10 {
            let _ = root_data_metadata_map_selected(field.bytes()?, batch.removals(), budget, 2)?;
            continue;
        }
        if field.number != 3 {
            if field.number == 1 || field.number == 8 {
                let _ = field.varint()?;
            }
            continue;
        }
        let payload = field.bytes()?;
        let (identifier, locator) = component_header(payload, budget, 2)?;
        let (_size, changed) = combined_transition_component_size(
            payload, identifier, locator, batch, new_token, true, budget, 2,
        )?;
        if changed {
            charge_combined_component_rewrite(
                payload,
                component_selector(identifier, locator),
                removals,
                new_token,
                budget,
                2,
            )?;
            for addition in batch
                .additions()
                .object_uuids
                .iter()
                .copied()
                .filter(|addition| {
                    addition.component.identifier == identifier
                        && addition.component.locator == locator
                })
            {
                precharge_object_uuid(addition, budget, 3)?;
            }
            for addition in batch
                .additions()
                .external_references
                .iter()
                .copied()
                .filter(|addition| {
                    addition.source.identifier == identifier && addition.source.locator == locator
                })
            {
                precharge_external(addition, budget, 3)?;
            }
        }
    }
    Ok(())
}

pub(super) fn charge_combined_addition_removal_candidate(
    source: &[u8],
    batch: CombinedSaveTokenBatch<'_>,
    output_size: usize,
    new_token: u64,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let removals = batch.removals();
    let additions = AdditionSaveTokenBatch::new(batch.additions(), batch.save_tokens());

    // Each candidate verification pass is charged against the source shape;
    // removal cannot enlarge it, while appended records are charged below.
    let mut removal_state = RemovalScanState::new(removals, budget)?;
    scan_removal_metadata(source, removals, &mut removal_state, budget, false)?;
    let mut addition_state =
        AdditionSaveTokenScanState::new(batch.additions(), batch.save_tokens(), budget)?;
    scan_combined_addition_save_token_metadata(
        source,
        additions,
        removals,
        ScanMode::Source,
        &mut addition_state,
        None,
        budget,
    )?;
    let mut save_state = SaveTokenScanState::new(batch.save_tokens(), budget)?;
    scan_save_token_metadata(
        source,
        batch.save_tokens(),
        SaveTokenScanMode::Source,
        &mut save_state,
        None,
        budget,
    )?;

    let growth = output_size.saturating_sub(source.len());
    if growth != 0 {
        budget.work(
            growth
                .checked_mul(3)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
    }
    for addition in batch.additions().object_uuids.iter().copied() {
        // Removal and addition verification each decode the new object map
        // entry; precharge both traversals before candidate allocation.
        for _ in 0..2 {
            precharge_object_uuid(addition, budget, 3)?;
        }
    }
    for addition in batch.additions().external_references.iter().copied() {
        for _ in 0..2 {
            precharge_external(addition, budget, 3)?;
        }
    }
    budget.message_len(output_size, 1)?;
    let _ = new_token;
    Ok(())
}
