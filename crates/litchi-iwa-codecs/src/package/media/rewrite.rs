use super::{
    COMPONENT_DATA_REFERENCE_FIELD, ComponentSnapshot, CountSink, DATA_IDENTIFIER_FIELD,
    DataReferenceOwnerAddition, DataReferenceOwnerCountUpdate, DataReferenceOwnerRemoval,
    InvalidReason, MediaRewriteBatch, OWNER_COUNT_FIELD, ROOT_COMPONENT_FIELD,
    ROOT_DATA_INFO_FIELD, RewriteError, Sink, WireField, component_facts, data_info_facts,
    data_reference_facts, data_replacement_for, emit_data_info, emit_field_header, emit_owner,
    emit_rewritten_data_info, emit_varint_field, fields, map_decode, next_field, owner_facts,
};

fn owner_additions_for<'a>(
    additions: &'a [DataReferenceOwnerAddition<'a>],
    component: ComponentSnapshot<'a>,
    data_identifier: u64,
) -> impl Iterator<Item = DataReferenceOwnerAddition<'a>> + 'a {
    additions.iter().copied().filter(move |addition| {
        addition.component.identifier == component.identifier
            && addition.component.locator == component.effective_locator()
            && addition.data_identifier == data_identifier
    })
}

fn owner_removals_for<'a>(
    removals: &'a [DataReferenceOwnerRemoval<'a>],
    component: ComponentSnapshot<'a>,
    data_identifier: u64,
) -> impl Iterator<Item = DataReferenceOwnerRemoval<'a>> + 'a {
    removals.iter().copied().filter(move |removal| {
        removal.component.identifier == component.identifier
            && removal.component.locator == component.effective_locator()
            && removal.data_identifier == data_identifier
    })
}

fn owner_updates_for<'a>(
    updates: &'a [DataReferenceOwnerCountUpdate<'a>],
    component: ComponentSnapshot<'a>,
    data_identifier: u64,
) -> impl Iterator<Item = DataReferenceOwnerCountUpdate<'a>> + 'a {
    updates.iter().copied().filter(move |update| {
        update.component.identifier == component.identifier
            && update.component.locator == component.effective_locator()
            && update.data_identifier == data_identifier
    })
}

fn component_rewrite_needed(
    component: ComponentSnapshot<'_>,
    batch: MediaRewriteBatch<'_>,
) -> bool {
    batch.owner_additions.iter().any(|addition| {
        addition.component.identifier == component.identifier
            && addition.component.locator == component.effective_locator()
    }) || batch.owner_removals.iter().any(|removal| {
        removal.component.identifier == component.identifier
            && removal.component.locator == component.effective_locator()
    }) || batch.owner_updates.iter().any(|update| {
        update.component.identifier == component.identifier
            && update.component.locator == component.effective_locator()
    })
}

fn original_parent_exists(payload: &[u8], data_identifier: u64) -> Result<bool, RewriteError> {
    let mut found = false;
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number != COMPONENT_DATA_REFERENCE_FIELD {
            continue;
        }
        let facts = data_reference_facts(field.payload(payload)).map_err(map_decode)?;
        if facts.data_identifier == data_identifier {
            if found {
                return Err(RewriteError::invalid(InvalidReason::DuplicateDataInfo));
            }
            found = true;
        }
    }
    Ok(found)
}

/// Rewrite only the selected owner count while retaining the source ordering
/// and byte representation of every other known field.  Selected owner
/// records with unknown fields are rejected during validation, so this helper
/// never has to guess how an extension interacts with the count transition.
fn emit_rewritten_owner<S: Sink>(
    sink: &mut S,
    payload: &[u8],
    update: DataReferenceOwnerCountUpdate<'_>,
    maximum: usize,
) -> Result<(), RewriteError> {
    let mut inner = CountSink { len: 0 };
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number == OWNER_COUNT_FIELD {
            emit_varint_field(
                &mut inner,
                OWNER_COUNT_FIELD,
                u64::from(update.new_count),
                usize::MAX,
            )?;
        } else {
            inner.emit(field_bytes(payload, field), usize::MAX)?;
        }
    }
    emit_field_header(sink, OWNER_COUNT_FIELD, 2, inner.len, maximum)?;
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number == OWNER_COUNT_FIELD {
            emit_varint_field(
                sink,
                OWNER_COUNT_FIELD,
                u64::from(update.new_count),
                maximum,
            )?;
        } else {
            sink.emit(field_bytes(payload, field), maximum)?;
        }
    }
    Ok(())
}

fn emit_rewritten_data_reference<S: Sink>(
    sink: &mut S,
    payload: &[u8],
    component: ComponentSnapshot<'_>,
    batch: MediaRewriteBatch<'_>,
    maximum: usize,
) -> Result<(), RewriteError> {
    let facts = data_reference_facts(payload).map_err(map_decode)?;
    let has_additions =
        owner_additions_for(batch.owner_additions, component, facts.data_identifier)
            .next()
            .is_some();
    let mut inner = CountSink { len: 0 };
    let mut retained_owners = 0usize;
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number == OWNER_COUNT_FIELD {
            let owner = owner_facts(field.payload(payload)).map_err(map_decode)?;
            let remove = owner_removals_for(batch.owner_removals, component, facts.data_identifier)
                .any(|removal| {
                    removal.object_identifier == owner.object_identifier
                        && removal.expected_count == owner.count
                });
            if remove {
                continue;
            }
            retained_owners = retained_owners
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            if let Some(update) =
                owner_updates_for(batch.owner_updates, component, facts.data_identifier).find(
                    |update| {
                        update.object_identifier == owner.object_identifier
                            && update.expected_count == owner.count
                    },
                )
            {
                emit_rewritten_owner(&mut inner, field.payload(payload), update, usize::MAX)?;
                continue;
            }
        }
        inner.emit(field_bytes(payload, field), usize::MAX)?;
    }
    for addition in owner_additions_for(batch.owner_additions, component, facts.data_identifier) {
        emit_owner(
            &mut inner,
            addition.object_identifier,
            addition.count,
            usize::MAX,
        )?;
    }
    if retained_owners == 0 && !has_additions {
        return Ok(());
    }
    emit_field_header(sink, COMPONENT_DATA_REFERENCE_FIELD, 2, inner.len, maximum)?;
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number == OWNER_COUNT_FIELD {
            let owner = owner_facts(field.payload(payload)).map_err(map_decode)?;
            let remove = owner_removals_for(batch.owner_removals, component, facts.data_identifier)
                .any(|removal| {
                    removal.object_identifier == owner.object_identifier
                        && removal.expected_count == owner.count
                });
            if remove {
                continue;
            }
            if let Some(update) =
                owner_updates_for(batch.owner_updates, component, facts.data_identifier).find(
                    |update| {
                        update.object_identifier == owner.object_identifier
                            && update.expected_count == owner.count
                    },
                )
            {
                emit_rewritten_owner(sink, field.payload(payload), update, maximum)?;
                continue;
            }
        }
        sink.emit(field_bytes(payload, field), maximum)?;
    }
    for addition in owner_additions_for(batch.owner_additions, component, facts.data_identifier) {
        emit_owner(sink, addition.object_identifier, addition.count, maximum)?;
    }
    Ok(())
}

fn emit_missing_data_reference<S: Sink>(
    sink: &mut S,
    component: ComponentSnapshot<'_>,
    data_identifier: u64,
    additions: &[DataReferenceOwnerAddition<'_>],
    maximum: usize,
) -> Result<(), RewriteError> {
    let mut inner = CountSink { len: 0 };
    emit_varint_field(
        &mut inner,
        DATA_IDENTIFIER_FIELD,
        data_identifier,
        usize::MAX,
    )?;
    for addition in owner_additions_for(additions, component, data_identifier) {
        emit_owner(
            &mut inner,
            addition.object_identifier,
            addition.count,
            usize::MAX,
        )?;
    }
    emit_field_header(sink, COMPONENT_DATA_REFERENCE_FIELD, 2, inner.len, maximum)?;
    emit_varint_field(sink, DATA_IDENTIFIER_FIELD, data_identifier, maximum)?;
    for addition in owner_additions_for(additions, component, data_identifier) {
        emit_owner(sink, addition.object_identifier, addition.count, maximum)?;
    }
    Ok(())
}

fn first_missing_parent_addition(
    additions: &[DataReferenceOwnerAddition<'_>],
    index: usize,
    component: ComponentSnapshot<'_>,
    data_identifier: u64,
) -> bool {
    !additions[..index].iter().any(|addition| {
        addition.component.identifier == component.identifier
            && addition.component.locator == component.effective_locator()
            && addition.data_identifier == data_identifier
    })
}

fn rewrite_component<S: Sink>(
    payload: &[u8],
    component: ComponentSnapshot<'_>,
    batch: MediaRewriteBatch<'_>,
    sink: &mut S,
    maximum: usize,
) -> Result<(), RewriteError> {
    for result in fields(payload) {
        let field = result.map_err(map_decode)?;
        if field.number == COMPONENT_DATA_REFERENCE_FIELD
            && component_rewrite_needed(component, batch)
        {
            let reference = field.payload(payload);
            let facts = data_reference_facts(reference).map_err(map_decode)?;
            let has_ops =
                owner_additions_for(batch.owner_additions, component, facts.data_identifier)
                    .next()
                    .is_some()
                    || owner_removals_for(batch.owner_removals, component, facts.data_identifier)
                        .next()
                        .is_some()
                    || owner_updates_for(batch.owner_updates, component, facts.data_identifier)
                        .next()
                        .is_some();
            if has_ops {
                emit_rewritten_data_reference(sink, reference, component, batch, maximum)?;
            } else {
                sink.emit(field_bytes(payload, field), maximum)?;
            }
        } else {
            sink.emit(field_bytes(payload, field), maximum)?;
        }
    }
    for (index, addition) in batch.owner_additions.iter().copied().enumerate() {
        if addition.component.identifier != component.identifier
            || addition.component.locator != component.effective_locator()
            || original_parent_exists(payload, addition.data_identifier)?
            || !first_missing_parent_addition(
                batch.owner_additions,
                index,
                component,
                addition.data_identifier,
            )
        {
            continue;
        }
        emit_missing_data_reference(
            sink,
            component,
            addition.data_identifier,
            batch.owner_additions,
            maximum,
        )?;
    }
    Ok(())
}

pub(super) fn field_bytes(source: &[u8], field: WireField) -> &[u8] {
    &source[field.start..field.end]
}

pub(super) fn rewrite_source<S: Sink>(
    source: &[u8],
    batch: MediaRewriteBatch<'_>,
    maximum: usize,
    sink: &mut S,
) -> Result<(), RewriteError> {
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        match field.number {
            ROOT_COMPONENT_FIELD => {
                let payload = field.payload(source);
                let component = component_facts(payload, false).map_err(map_decode)?;
                if component_rewrite_needed(component, batch) {
                    let mut inner = CountSink { len: 0 };
                    rewrite_component(payload, component, batch, &mut inner, usize::MAX)?;
                    emit_field_header(sink, ROOT_COMPONENT_FIELD, 2, inner.len, maximum)?;
                    rewrite_component(payload, component, batch, sink, maximum)?;
                } else {
                    sink.emit(field_bytes(source, field), maximum)?;
                }
            },
            ROOT_DATA_INFO_FIELD => {
                let snapshot = data_info_facts(field.payload(source)).map_err(map_decode)?;
                if batch
                    .data_removals
                    .iter()
                    .any(|removal| removal.identifier == snapshot.identifier)
                {
                    continue;
                }
                if let Some(replacement) =
                    data_replacement_for(batch.data_replacements, snapshot.identifier)
                {
                    if replacement.expected_digest == replacement.replacement_digest
                        && replacement.expected_materialized_length
                            == replacement.replacement_materialized_length
                    {
                        // A semantic no-op must retain even non-canonical
                        // source field headers and varints byte-for-byte.
                        sink.emit(field_bytes(source, field), maximum)?;
                    } else {
                        emit_rewritten_data_info(
                            sink,
                            field.payload(source),
                            replacement,
                            maximum,
                        )?;
                    }
                } else {
                    sink.emit(field_bytes(source, field), maximum)?;
                }
            },
            _ => sink.emit(field_bytes(source, field), maximum)?,
        }
    }
    for addition in batch.data_additions.iter().copied() {
        emit_data_info(sink, addition, maximum)?;
    }
    Ok(())
}
