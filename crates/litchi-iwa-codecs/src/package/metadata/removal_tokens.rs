use super::{
    Budget, ComponentSelector, Field, InvalidReason, RemovalSaveTokenBatch, RemovalScanState,
    RewriteError, SaveTokenBatch, SaveTokenScanMode, SaveTokenScanState, checked_add,
    checked_append, checked_put_key, checked_put_varint, checked_put_varint_field,
    component_header, data_reference_rewrite, external_field_selected, length_delimited_field_len,
    next_field, object_field_selected, rewrite_data_reference_field,
    root_data_metadata_map_selected, scan_removal_metadata, scan_save_token_metadata,
    varint_field_len,
};

pub(super) fn combined_output_size(
    source: &[u8],
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut output = 0usize;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
                output = checked_add(
                    output,
                    if batch.removals.changes_last_object_identifier() {
                        varint_field_len(1, batch.removals.output_last_object_identifier())
                    } else {
                        field.raw.len()
                    },
                )?;
            },
            3 => {
                let payload = field.bytes()?;
                let (identifier, locator) = component_header(payload, budget, 2)?;
                let (new_len, changed) = combined_component_size(
                    payload, identifier, locator, batch, new_root, true, budget, 2,
                )?;
                output = checked_add(
                    output,
                    if changed {
                        length_delimited_field_len(3, new_len)?
                    } else {
                        field.raw.len()
                    },
                )?;
            },
            10 if root_data_metadata_map_selected(field.bytes()?, batch.removals, budget, 2)? => {},
            8 => {
                let _ = field.varint()?;
                if has_root_token {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                has_root_token = true;
                output = checked_add(output, varint_field_len(8, new_root))?;
            },
            _ => output = checked_add(output, field.raw.len())?,
        }
    }
    if !has_root_token {
        output = checked_add(output, varint_field_len(8, new_root))?;
    }
    Ok(output)
}

pub(super) fn combined_component_size(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    current: bool,
    budget: &mut Budget,
    depth: u32,
) -> Result<(usize, bool), RewriteError> {
    budget.message(source, depth)?;
    let selected_token =
        current && save_token_component_selected(component, locator, batch.save_tokens, budget)?;
    let mut output = 0usize;
    let mut token_seen = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        let keep = match field.number {
            6 => !external_field_selected(
                field.bytes()?,
                component,
                locator,
                batch.removals,
                budget,
                depth + 1,
            )?,
            7 => {
                let rewrite = data_reference_rewrite(
                    field.bytes()?,
                    component,
                    locator,
                    batch.removals,
                    budget,
                    depth + 1,
                )?;
                if rewrite.selected == 0 {
                    output = checked_add(output, field.raw.len())?;
                } else if rewrite.surviving_owners != 0 {
                    output =
                        checked_add(output, length_delimited_field_len(7, rewrite.payload_size)?)?;
                }
                false
            },
            11 => !object_field_selected(
                field.bytes()?,
                component,
                locator,
                batch.removals,
                budget,
                depth + 1,
            )?,
            12 if selected_token => {
                let _ = field.varint()?;
                if token_seen {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                token_seen = true;
                output = checked_add(output, varint_field_len(12, new_root))?;
                false
            },
            12 => {
                let _ = field.varint()?;
                if token_seen {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                token_seen = true;
                true
            },
            _ => true,
        };
        if keep {
            output = checked_add(output, field.raw.len())?;
        }
    }
    if selected_token && !token_seen {
        output = checked_add(output, varint_field_len(12, new_root))?;
    }
    let changed = selected_token || output != source.len();
    Ok((output, changed))
}

fn save_token_component_selected(
    component: u64,
    locator: &str,
    batch: SaveTokenBatch<'_>,
    budget: &mut Budget,
) -> Result<bool, RewriteError> {
    let mut selected = false;
    for selector in batch.components.iter().copied() {
        budget.work(
            selector
                .locator
                .len()
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
        selected |= selector.identifier == component && selector.locator == locator;
    }
    Ok(selected)
}

pub(super) fn charge_combined_rewrite(
    source: &[u8],
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 10 {
            let _ = root_data_metadata_map_selected(field.bytes()?, batch.removals, budget, 2)?;
            continue;
        }
        if field.number != 3 {
            continue;
        }
        let payload = field.bytes()?;
        let (identifier, locator) = component_header(payload, budget, 2)?;
        let (_size, changed) = combined_component_size(
            payload, identifier, locator, batch, new_root, true, budget, 2,
        )?;
        if changed {
            charge_combined_component_rewrite(
                payload,
                component_selector(identifier, locator),
                batch,
                new_root,
                budget,
                2,
            )?;
        }
    }
    Ok(())
}

pub(super) fn component_selector<'source>(
    identifier: u64,
    locator: &'source str,
) -> ComponentSelector<'source> {
    ComponentSelector::new(identifier, locator)
}

pub(super) fn charge_combined_component_rewrite(
    source: &[u8],
    component: ComponentSelector<'_>,
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let selected_token = save_token_component_selected(
        component.identifier,
        component.locator,
        batch.save_tokens,
        budget,
    )?;
    let mut token_seen = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 => {
                let _ = external_field_selected(
                    field.bytes()?,
                    component.identifier,
                    component.locator,
                    batch.removals,
                    budget,
                    depth + 1,
                )?;
            },
            7 => {
                let _ = data_reference_rewrite(
                    field.bytes()?,
                    component.identifier,
                    component.locator,
                    batch.removals,
                    budget,
                    depth + 1,
                )?;
            },
            11 => {
                let _ = object_field_selected(
                    field.bytes()?,
                    component.identifier,
                    component.locator,
                    batch.removals,
                    budget,
                    depth + 1,
                )?;
            },
            12 => {
                let _ = field.varint()?;
                if selected_token {
                    if token_seen {
                        return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                    }
                    token_seen = true;
                    let _ = varint_field_len(12, new_root);
                }
            },
            _ => {},
        }
    }
    if selected_token && !token_seen {
        budget.field()?;
    }
    Ok(())
}

pub(super) fn charge_combined_candidate_verification(
    source: &[u8],
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    output_size: usize,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    // The removal scan over the source is a conservative upper bound for the
    // candidate: removals can only delete fields and references.
    let mut removal_state = RemovalScanState::new(batch.removals, budget)?;
    scan_removal_metadata(source, batch.removals, &mut removal_state, budget, false)?;

    // Save-token candidate work has the same component graph plus possible
    // canonical field-8/12 insertions.  Use the strict source parser for
    // Buffa parity and charge the output-size delta for inserted bytes.
    let mut save_state = SaveTokenScanState::new(batch.save_tokens, budget)?;
    scan_save_token_metadata(
        source,
        batch.save_tokens,
        SaveTokenScanMode::Source,
        &mut save_state,
        None,
        budget,
    )?;
    // Both verification traversals consume the candidate message.  The
    // source scan above is a conservative shape for each traversal, but a
    // token append can make the candidate larger than the source.  Charge
    // that growth for both traversals; otherwise a highly compressible
    // metadata payload with absent tokens could cross the work limit only
    // after the output allocation.
    if output_size > source.len() {
        let growth = output_size - source.len();
        budget.work(
            growth
                .checked_mul(2)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
    }

    // `scan_removal_metadata` and `scan_save_token_metadata` both parse every
    // candidate field.  The source scan cannot see the root field 8 or a
    // selected component field 12 that the rewrite will append, so charge
    // those fields once per candidate traversal before reserving the output.
    let inserted_fields = usize::from(save_state.root_token.is_none())
        .checked_add(
            save_state
                .selectors
                .iter()
                .filter(|matched| {
                    matched.identifier == 1
                        && matched.locator == 1
                        && matched.exact == 1
                        && matched.token.is_none()
                })
                .count(),
        )
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let inserted_fields = inserted_fields
        .checked_mul(2)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    for _ in 0..inserted_fields {
        budget.field()?;
    }
    let _ = new_root;
    Ok(())
}

pub(super) fn rewrite_combined_into(
    source: &[u8],
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                if batch.removals.changes_last_object_identifier() {
                    let _ = field.varint()?;
                    checked_put_varint_field(
                        output,
                        1,
                        batch.removals.output_last_object_identifier(),
                    )?;
                } else {
                    checked_append(output, field.raw)?;
                }
            },
            3 => rewrite_combined_component(field, batch, new_root, output, budget, 2)?,
            10 if root_data_metadata_map_selected(field.bytes()?, batch.removals, budget, 2)? => {},
            8 => {
                let _ = field.varint()?;
                has_root_token = true;
                checked_put_varint_field(output, 8, new_root)?;
            },
            _ => checked_append(output, field.raw)?,
        }
    }
    if !has_root_token {
        checked_put_varint_field(output, 8, new_root)?;
    }
    Ok(())
}

fn rewrite_combined_component(
    field: Field<'_>,
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let source = field.bytes()?;
    let (identifier, locator) = component_header(source, budget, depth)?;
    let (size, changed) = combined_component_size(
        source, identifier, locator, batch, new_root, true, budget, depth,
    )?;
    if !changed {
        checked_append(output, field.raw)?;
        return Ok(());
    }
    budget.changed_component()?;
    checked_put_key(output, field.number, 2)?;
    checked_put_varint(
        output,
        u64::try_from(size)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    rewrite_combined_component_payload(
        source, identifier, locator, batch, new_root, output, budget, depth,
    )?;
    Ok(())
}

pub(super) fn rewrite_combined_component_payload(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalSaveTokenBatch<'_>,
    new_root: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let selected_token =
        save_token_component_selected(component, locator, batch.save_tokens, budget)?;
    let mut token_seen = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 if external_field_selected(
                field.bytes()?,
                component,
                locator,
                batch.removals,
                budget,
                depth + 1,
            )? => {},
            7 => rewrite_data_reference_field(
                field,
                component,
                locator,
                batch.removals,
                output,
                budget,
                depth + 1,
            )?,
            11 if object_field_selected(
                field.bytes()?,
                component,
                locator,
                batch.removals,
                budget,
                depth + 1,
            )? => {},
            12 if selected_token => {
                let _ = field.varint()?;
                if token_seen {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                token_seen = true;
                checked_put_varint_field(output, 12, new_root)?;
            },
            _ => checked_append(output, field.raw)?,
        }
    }
    if selected_token && !token_seen {
        checked_put_varint_field(output, 12, new_root)?;
    }
    Ok(())
}
