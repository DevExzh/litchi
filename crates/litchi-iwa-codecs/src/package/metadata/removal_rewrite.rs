use super::{
    Budget, Field, InvalidReason, RemovalBatch, RewriteError, checked_add, checked_append,
    checked_put_key, checked_put_varint, checked_put_varint_field, component_header,
    decode_data_owner, decode_external_reference, decode_object_uuid, length_delimited_field_len,
    next_field, put_key, put_varint, root_data_metadata_map_selected, set_once, varint_field_len,
};

pub(super) fn removal_output_size(
    source: &[u8],
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut size = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 10 && root_data_metadata_map_selected(field.bytes()?, batch, budget, 2)?
        {
            continue;
        }
        if field.number == 1 {
            let _ = field.varint()?;
            size = checked_add(
                size,
                if batch.changes_last_object_identifier() {
                    varint_field_len(1, batch.output_last_object_identifier())
                } else {
                    field.raw.len()
                },
            )?;
            continue;
        }
        if field.number != 3 {
            size = checked_add(size, field.raw.len())?;
            continue;
        }
        let payload = field.bytes()?;
        let (identifier, locator) = component_header(payload, budget, 2)?;
        let new_len = removal_component_size(payload, identifier, locator, batch, budget, 2)?;
        size = checked_add(
            size,
            if new_len == payload.len() {
                field.raw.len()
            } else {
                length_delimited_field_len(3, new_len)?
            },
        )?;
    }
    Ok(size)
}

fn removal_component_size(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<usize, RewriteError> {
    budget.message(source, depth)?;
    let mut size = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        let keep = match field.number {
            6 => !external_field_selected(
                field.bytes()?,
                component,
                locator,
                batch,
                budget,
                depth + 1,
            )?,
            7 => {
                let rewrite = data_reference_rewrite(
                    field.bytes()?,
                    component,
                    locator,
                    batch,
                    budget,
                    depth + 1,
                )?;
                if rewrite.selected == 0 {
                    size = checked_add(size, field.raw.len())?;
                } else if rewrite.surviving_owners != 0 {
                    size = checked_add(size, length_delimited_field_len(7, rewrite.payload_size)?)?;
                }
                false
            },
            11 => !object_field_selected(
                field.bytes()?,
                component,
                locator,
                batch,
                budget,
                depth + 1,
            )?,
            _ => true,
        };
        if keep {
            size = checked_add(size, field.raw.len())?;
        }
    }
    Ok(size)
}

pub(super) fn object_field_selected(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<bool, RewriteError> {
    let entry = decode_object_uuid(source, budget, depth)?;
    let mut selected = false;
    for removal in batch.object_uuids.iter() {
        budget.work(1)?;
        selected |= removal.component.identifier == component
            && removal.component.locator == locator
            && removal.object_identifier == entry.object
            && removal.expected_uuid == entry.uuid;
    }
    if selected && entry.unknown_fields {
        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
    }
    Ok(selected)
}

pub(super) fn external_field_selected(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<bool, RewriteError> {
    let reference = decode_external_reference(source, budget, depth)?;
    let mut selected = false;
    for removal in batch.external_references.iter() {
        budget.work(1)?;
        selected |= removal.source.identifier == component
            && removal.source.locator == locator
            && removal.target.identifier == reference.target
            && Some(removal.object_identifier) == reference.object
            && removal.expected_is_weak == reference.is_weak;
    }
    if selected && reference.unknown_fields {
        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
    }
    Ok(selected)
}

#[derive(Clone, Copy)]
pub(super) struct DataReferenceRewrite {
    pub(super) payload_size: usize,
    pub(super) selected: usize,
    pub(super) surviving_owners: usize,
}

pub(super) fn data_reference_rewrite(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<DataReferenceRewrite, RewriteError> {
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
    let data_identifier =
        data_identifier.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut size = 0usize;
    let mut selected_count = 0usize;
    let mut surviving_owners = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 2 {
            size = checked_add(size, field.raw.len())?;
            continue;
        }
        let (object, count, owner_unknown_fields) =
            decode_data_owner(field.bytes()?, budget, depth + 1)?;
        let mut selected = false;
        for removal in batch.data_reference_owners.iter() {
            budget.work(1)?;
            selected |= removal.component.identifier == component
                && removal.component.locator == locator
                && removal.data_identifier == data_identifier
                && removal.object_identifier == object
                && removal.expected_count == count;
        }
        if !selected {
            surviving_owners = checked_add(surviving_owners, 1)?;
            size = checked_add(size, field.raw.len())?;
        } else {
            if owner_unknown_fields {
                return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
            }
            selected_count = checked_add(selected_count, 1)?;
        }
    }
    if selected_count != 0 && surviving_owners == 0 && unknown_fields {
        return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
    }
    Ok(DataReferenceRewrite {
        payload_size: size,
        selected: selected_count,
        surviving_owners,
    })
}

pub(super) fn charge_removal_rewrite(
    source: &[u8],
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 10 {
            let _ = root_data_metadata_map_selected(field.bytes()?, batch, budget, 2)?;
        } else if field.number == 3 {
            let payload = field.bytes()?;
            let (component, locator) = component_header(payload, budget, 2)?;
            let size = removal_component_size(payload, component, locator, batch, budget, 2)?;
            if size != payload.len() {
                charge_removal_component_rewrite(payload, component, locator, batch, budget, 2)?;
            }
        }
    }
    Ok(())
}

/// Meter the payload traversal performed after a component's size changes.
///
/// `removal_component_size` is also used by the output-sizing pass, but a
/// changed component is subsequently visited once more by
/// `rewrite_removal_component`.  Keeping this traversal explicit ensures the
/// plain removal path preflights the same work that the writer performs before
/// it reserves its candidate buffer.
fn charge_removal_component_rewrite(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 => {
                let _ = external_field_selected(
                    field.bytes()?,
                    component,
                    locator,
                    batch,
                    budget,
                    depth + 1,
                )?;
            },
            7 => charge_data_reference_rewrite(
                field.bytes()?,
                component,
                locator,
                batch,
                budget,
                depth + 1,
            )?,
            11 => {
                let _ = object_field_selected(
                    field.bytes()?,
                    component,
                    locator,
                    batch,
                    budget,
                    depth + 1,
                )?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn charge_data_reference_rewrite(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let rewrite = data_reference_rewrite(source, component, locator, batch, budget, depth)?;
    if rewrite.selected == 0 || rewrite.surviving_owners == 0 {
        return Ok(());
    }

    let mut data_identifier = None;
    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 1 {
            set_once(&mut data_identifier, field.varint()?)?;
        }
    }
    let data_identifier =
        data_identifier.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;

    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 2 {
            continue;
        }
        let (object, count, owner_unknown_fields) =
            decode_data_owner(field.bytes()?, budget, depth + 1)?;
        let mut selected = false;
        for removal in batch.data_reference_owners.iter() {
            budget.work(1)?;
            selected |= removal.component.identifier == component
                && removal.component.locator == locator
                && removal.data_identifier == data_identifier
                && removal.object_identifier == object
                && removal.expected_count == count;
        }
        if selected && owner_unknown_fields {
            return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
        }
    }
    Ok(())
}

pub(super) fn rewrite_removals_into(
    source: &[u8],
    batch: RemovalBatch<'_>,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 10 && root_data_metadata_map_selected(field.bytes()?, batch, budget, 2)?
        {
            continue;
        }
        if field.number == 1 {
            if batch.changes_last_object_identifier() {
                let _ = field.varint()?;
                checked_put_varint_field(output, 1, batch.output_last_object_identifier())?;
            } else {
                checked_append(output, field.raw)?;
            }
            continue;
        }
        if field.number != 3 {
            output.extend_from_slice(field.raw);
            continue;
        }
        let payload = field.bytes()?;
        let (component, locator) = component_header(payload, budget, 2)?;
        let new_len = removal_component_size(payload, component, locator, batch, budget, 2)?;
        if new_len == payload.len() {
            output.extend_from_slice(field.raw);
            continue;
        }
        budget.changed_component()?;
        put_key(output, 3, 2);
        put_varint(
            output,
            u64::try_from(new_len)
                .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
        );
        rewrite_removal_component(payload, component, locator, batch, output, budget, 2)?;
    }
    Ok(())
}

fn rewrite_removal_component(
    source: &[u8],
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 if external_field_selected(
                field.bytes()?,
                component,
                locator,
                batch,
                budget,
                depth + 1,
            )? => {},
            11 if object_field_selected(
                field.bytes()?,
                component,
                locator,
                batch,
                budget,
                depth + 1,
            )? => {},
            7 => rewrite_data_reference_field(
                field,
                component,
                locator,
                batch,
                output,
                budget,
                depth + 1,
            )?,
            _ => output.extend_from_slice(field.raw),
        }
    }
    Ok(())
}

pub(super) fn rewrite_data_reference_field(
    field: Field<'_>,
    component: u64,
    locator: &str,
    batch: RemovalBatch<'_>,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let source = field.bytes()?;
    let rewrite = data_reference_rewrite(source, component, locator, batch, budget, depth)?;
    if rewrite.selected == 0 {
        checked_append(output, field.raw)?;
        return Ok(());
    }
    if rewrite.surviving_owners == 0 {
        return Ok(());
    }
    let mut data_identifier = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 1 {
            set_once(&mut data_identifier, field.varint()?)?;
        }
    }
    let data_identifier =
        data_identifier.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    checked_put_key(output, 7, 2)?;
    checked_put_varint(
        output,
        u64::try_from(rewrite.payload_size)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == 2 {
            let (object, count, owner_unknown_fields) =
                decode_data_owner(field.bytes()?, budget, depth + 1)?;
            let mut selected = false;
            for removal in batch.data_reference_owners.iter() {
                budget.work(1)?;
                selected |= removal.component.identifier == component
                    && removal.component.locator == locator
                    && removal.data_identifier == data_identifier
                    && removal.object_identifier == object
                    && removal.expected_count == count;
            }
            if selected {
                if owner_unknown_fields {
                    return Err(RewriteError::invalid(InvalidReason::RemovalMismatch));
                }
                continue;
            }
        }
        checked_append(output, field.raw)?;
    }
    Ok(())
}
