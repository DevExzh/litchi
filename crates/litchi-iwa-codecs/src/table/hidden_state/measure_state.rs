use super::{
    CandidateVerificationAccounting, DecodeError, EXTENT_BASE_STATES_FIELD, EXTENT_DIRECTION_FIELD,
    EXTENT_FILTER_SET_FIELD, EXTENT_NEEDS_FILTER_UPDATE_FIELD, EXTENT_UID_FIELD,
    HiddenStateExtentSnapshot, HiddenStatesOwnerSnapshot, HiddenStatesSnapshot, MeasureContext,
    OWNER_STATES_FIELD, OWNER_UID_FIELD, ROW_STATE_FILTERED_FIELD, ROW_STATE_PIVOT_HIDDEN_FIELD,
    ROW_STATE_UID_FIELD, ROW_STATE_USER_HIDDEN_FIELD, RewriteIndexPlan, RowOrColumnStateSnapshot,
    STATE_COLUMN_EXTENT_FIELD, STATE_ROW_EXTENT_FIELD, STATE_UID_FIELD,
    account_canonical_hidden_states, account_canonical_row_state, add_len,
    canonical_hidden_states_len, canonical_reference_len, canonical_row_state_len, child_depth,
    field_bytes, find_uid_index, for_each_field_for_emit, is_matched, length_delimited_len,
    mark_match, measure_optional_bool_field, measure_reference_payload_rewrite_with_context,
    measure_uuid_payload_rewrite_with_context, source_field_payload, source_reference_matches,
    source_uuid_matches, source_varint_matches, state_uid_from_payload, varint_field_len,
};

pub(super) fn measure_owner(
    source: &[u8],
    desired: &HiddenStatesOwnerSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
) -> Result<usize, DecodeError> {
    let mut verification = CandidateVerificationAccounting::default();
    let mut context = MeasureContext {
        verification: &mut verification,
        max_fields: usize::MAX,
    };
    measure_owner_with_context(source, desired, index_plan, matched, 1, &mut context)
}

pub(super) fn measure_owner_with_context(
    source: &[u8],
    desired: &HiddenStatesOwnerSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    depth: u32,
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut owner_seen = false;
    let mut owner_uid_payload_len = None;
    let mut omitted_fields = 0usize;
    let mut appended_fields = 0usize;
    let desired_range = index_plan.owner_range.ok_or_else(DecodeError::projection)?;
    for_each_field_for_emit(source, |field| {
        match field.number {
            OWNER_UID_FIELD => {
                if owner_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStatesOwnerArchive.owner_uid",
                    ));
                }
                owner_seen = true;
                if source_uuid_matches(source, field, desired.owner_uid)? {
                    add_len(&mut total, field.end - field.start)?;
                    let payload = field_bytes(source, field)?;
                    owner_uid_payload_len = Some(payload.len());
                    context.source_leaf(payload, child_depth(depth)?)?;
                } else {
                    let payload_len = measure_uuid_payload_rewrite_with_context(
                        field_bytes(source, field)?,
                        desired.owner_uid,
                        context,
                        child_depth(depth)?,
                    )?;
                    owner_uid_payload_len = Some(payload_len);
                    add_len(
                        &mut total,
                        length_delimited_len(OWNER_UID_FIELD, payload_len)?,
                    )?;
                }
            },
            OWNER_STATES_FIELD => {
                let payload = source_field_payload(source, field)?;
                let Some(uid) = state_uid_from_payload(payload)? else {
                    return Err(DecodeError::projection());
                };
                if let Some(index) = find_uid_index(index_plan, desired_range, uid)? {
                    mark_match(matched, desired_range, index)?;
                    let state = &desired.hidden_states[index];
                    let state_depth = child_depth(depth)?;
                    add_len(
                        &mut total,
                        length_delimited_len(
                            OWNER_STATES_FIELD,
                            measure_hidden_states_with_context(
                                payload,
                                state,
                                index_plan,
                                matched,
                                state_depth,
                                context,
                            )?,
                        )?,
                    )?;
                } else {
                    omitted_fields = omitted_fields
                        .checked_add(1)
                        .ok_or_else(DecodeError::projection)?;
                }
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !owner_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStatesOwnerArchive.owner_uid",
        ));
    }
    for (index, state) in desired.hidden_states.iter().enumerate() {
        if !is_matched(matched, desired_range, index)? {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            account_canonical_hidden_states(state, context, child_depth(depth)?)?;
            add_len(
                &mut total,
                length_delimited_len(OWNER_STATES_FIELD, canonical_hidden_states_len(state)?)?,
            )?;
        }
    }
    context.source_message(source, total, omitted_fields, appended_fields, depth)?;
    context.candidate_owner(
        desired,
        owner_uid_payload_len.ok_or_else(DecodeError::projection)?,
    )?;
    Ok(total)
}

pub(super) fn measure_hidden_states(
    source: &[u8],
    desired: &HiddenStatesSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
) -> Result<usize, DecodeError> {
    let mut verification = CandidateVerificationAccounting::default();
    let mut context = MeasureContext {
        verification: &mut verification,
        max_fields: usize::MAX,
    };
    measure_hidden_states_with_context(source, desired, index_plan, matched, 1, &mut context)
}

fn measure_hidden_states_with_context(
    source: &[u8],
    desired: &HiddenStatesSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    depth: u32,
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut uid_seen = false;
    let mut column_seen = false;
    let mut row_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            STATE_UID_FIELD => {
                if uid_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStatesArchive.hidden_states_uid",
                    ));
                }
                uid_seen = true;
                if source_uuid_matches(source, field, desired.hidden_states_uid)? {
                    add_len(&mut total, field.end - field.start)?;
                    context.source_leaf(field_bytes(source, field)?, child_depth(depth)?)?;
                } else {
                    let payload = field_bytes(source, field)?;
                    let payload_len = measure_uuid_payload_rewrite_with_context(
                        payload,
                        desired.hidden_states_uid,
                        context,
                        child_depth(depth)?,
                    )?;
                    add_len(
                        &mut total,
                        length_delimited_len(STATE_UID_FIELD, payload_len)?,
                    )?;
                }
            },
            STATE_COLUMN_EXTENT_FIELD => {
                if column_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStatesArchive.column_hidden_state_extent",
                    ));
                }
                column_seen = true;
                let payload = source_field_payload(source, field)?;
                add_len(
                    &mut total,
                    length_delimited_len(
                        STATE_COLUMN_EXTENT_FIELD,
                        measure_extent_with_context(
                            payload,
                            desired.column_hidden_state_extent(),
                            index_plan,
                            matched,
                            child_depth(depth)?,
                            context,
                        )?,
                    )?,
                )?;
            },
            STATE_ROW_EXTENT_FIELD => {
                if row_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStatesArchive.row_hidden_state_extent",
                    ));
                }
                row_seen = true;
                let payload = source_field_payload(source, field)?;
                add_len(
                    &mut total,
                    length_delimited_len(
                        STATE_ROW_EXTENT_FIELD,
                        measure_extent_with_context(
                            payload,
                            desired.row_hidden_state_extent(),
                            index_plan,
                            matched,
                            child_depth(depth)?,
                            context,
                        )?,
                    )?,
                )?;
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !uid_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStatesArchive.hidden_states_uid",
        ));
    }
    if !column_seen || !row_seen {
        return Err(DecodeError::missing("TST.HiddenStatesArchive.extent"));
    }
    context.source_message(source, total, 0, 0, depth)?;
    context.candidate_hidden_states(desired)?;
    Ok(total)
}

pub(super) fn measure_extent(
    source: &[u8],
    desired: &HiddenStateExtentSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
) -> Result<usize, DecodeError> {
    let mut verification = CandidateVerificationAccounting::default();
    let mut context = MeasureContext {
        verification: &mut verification,
        max_fields: usize::MAX,
    };
    measure_extent_with_context(source, desired, index_plan, matched, 1, &mut context)
}

pub(super) fn measure_extent_with_context(
    source: &[u8],
    desired: &HiddenStateExtentSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    depth: u32,
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut uid_seen = false;
    let mut direction_seen = false;
    let mut needs_filter_seen = false;
    let mut filter_set_seen = false;
    let mut omitted_fields = 0usize;
    let mut appended_fields = 0usize;
    let desired_range = index_plan
        .extent_range(desired.hidden_state_extent_uid)
        .ok_or_else(DecodeError::projection)?;
    for_each_field_for_emit(source, |field| {
        match field.number {
            EXTENT_UID_FIELD => {
                if uid_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStateExtentArchive.hidden_state_extent_uid",
                    ));
                }
                uid_seen = true;
                if source_uuid_matches(source, field, desired.hidden_state_extent_uid)? {
                    add_len(&mut total, field.end - field.start)?;
                    context.source_leaf(field_bytes(source, field)?, child_depth(depth)?)?;
                } else {
                    let payload = field_bytes(source, field)?;
                    let payload_len = measure_uuid_payload_rewrite_with_context(
                        payload,
                        desired.hidden_state_extent_uid,
                        context,
                        child_depth(depth)?,
                    )?;
                    add_len(
                        &mut total,
                        length_delimited_len(EXTENT_UID_FIELD, payload_len)?,
                    )?;
                }
            },
            EXTENT_DIRECTION_FIELD => {
                if direction_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStateExtentArchive.row_or_column_direction",
                    ));
                }
                direction_seen = true;
                if source_varint_matches(source, field, desired.direction.native_value() as u64)? {
                    add_len(&mut total, field.end - field.start)?;
                } else {
                    add_len(
                        &mut total,
                        varint_field_len(
                            EXTENT_DIRECTION_FIELD,
                            desired.direction.native_value() as u64,
                        ),
                    )?;
                }
            },
            EXTENT_BASE_STATES_FIELD => {
                let payload = source_field_payload(source, field)?;
                let Some(uid) = state_uid_from_payload(payload)? else {
                    return Err(DecodeError::projection());
                };
                if let Some(index) = find_uid_index(index_plan, desired_range, uid)? {
                    mark_match(matched, desired_range, index)?;
                    let state = &desired.base_hidden_states[index];
                    add_len(
                        &mut total,
                        length_delimited_len(
                            EXTENT_BASE_STATES_FIELD,
                            measure_row_state_with_context(
                                payload,
                                state,
                                child_depth(depth)?,
                                context,
                            )?,
                        )?,
                    )?;
                } else {
                    omitted_fields = omitted_fields
                        .checked_add(1)
                        .ok_or_else(DecodeError::projection)?;
                }
            },
            EXTENT_NEEDS_FILTER_UPDATE_FIELD => {
                needs_filter_seen = true;
                if desired.needs_to_update_filter_set_for_import.is_some() {
                    measure_optional_bool_field(
                        &mut total,
                        source,
                        field,
                        EXTENT_NEEDS_FILTER_UPDATE_FIELD,
                        desired.needs_to_update_filter_set_for_import,
                    )?;
                } else {
                    omitted_fields = omitted_fields
                        .checked_add(1)
                        .ok_or_else(DecodeError::projection)?;
                }
            },
            EXTENT_FILTER_SET_FIELD => {
                filter_set_seen = true;
                if let Some(reference) = desired.filter_set {
                    if source_reference_matches(source, field, reference)? {
                        add_len(&mut total, field.end - field.start)?;
                        context.source_leaf(field_bytes(source, field)?, child_depth(depth)?)?;
                    } else {
                        let payload = field_bytes(source, field)?;
                        let payload_len = measure_reference_payload_rewrite_with_context(
                            payload,
                            reference,
                            context,
                            child_depth(depth)?,
                        )?;
                        add_len(
                            &mut total,
                            length_delimited_len(EXTENT_FILTER_SET_FIELD, payload_len)?,
                        )?;
                    }
                } else {
                    omitted_fields = omitted_fields
                        .checked_add(1)
                        .ok_or_else(DecodeError::projection)?;
                }
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !uid_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStateExtentArchive.hidden_state_extent_uid",
        ));
    }
    if !direction_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStateExtentArchive.row_or_column_direction",
        ));
    }
    for (index, state) in desired.base_hidden_states.iter().enumerate() {
        if !is_matched(matched, desired_range, index)? {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            account_canonical_row_state(state, context, child_depth(depth)?)?;
            add_len(
                &mut total,
                length_delimited_len(EXTENT_BASE_STATES_FIELD, canonical_row_state_len(state)?)?,
            )?;
        }
    }
    if !needs_filter_seen && let Some(value) = desired.needs_to_update_filter_set_for_import {
        appended_fields = appended_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        add_len(
            &mut total,
            varint_field_len(EXTENT_NEEDS_FILTER_UPDATE_FIELD, u64::from(value)),
        )?;
    }
    if !filter_set_seen && let Some(reference) = desired.filter_set {
        appended_fields = appended_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        context.canonical_reference(reference, child_depth(depth)?)?;
        add_len(
            &mut total,
            length_delimited_len(EXTENT_FILTER_SET_FIELD, canonical_reference_len(reference))?,
        )?;
    }
    context.source_message(source, total, omitted_fields, appended_fields, depth)?;
    context.candidate_extent(desired)?;
    Ok(total)
}

pub(super) fn measure_row_state(
    source: &[u8],
    desired: &RowOrColumnStateSnapshot,
) -> Result<usize, DecodeError> {
    let mut verification = CandidateVerificationAccounting::default();
    let mut context = MeasureContext {
        verification: &mut verification,
        max_fields: usize::MAX,
    };
    measure_row_state_with_context(source, desired, 1, &mut context)
}

pub(super) fn measure_row_state_with_context(
    source: &[u8],
    desired: &RowOrColumnStateSnapshot,
    depth: u32,
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut uid_seen = false;
    let mut replaced = [false; 3];
    let mut omitted_fields = 0usize;
    let mut appended_fields = 0usize;
    for_each_field_for_emit(source, |field| {
        match field.number {
            ROW_STATE_UID_FIELD => {
                if uid_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStateExtentArchive.RowOrColumnState.row_or_column_uid",
                    ));
                }
                uid_seen = true;
                if source_uuid_matches(source, field, desired.row_or_column_uid)? {
                    add_len(&mut total, field.end - field.start)?;
                    context.source_leaf(field_bytes(source, field)?, child_depth(depth)?)?;
                } else {
                    let payload = field_bytes(source, field)?;
                    let payload_len = measure_uuid_payload_rewrite_with_context(
                        payload,
                        desired.row_or_column_uid,
                        context,
                        child_depth(depth)?,
                    )?;
                    add_len(
                        &mut total,
                        length_delimited_len(ROW_STATE_UID_FIELD, payload_len)?,
                    )?;
                }
            },
            ROW_STATE_USER_HIDDEN_FIELD => {
                replaced[0] = true;
                measure_optional_bool_field(
                    &mut total,
                    source,
                    field,
                    ROW_STATE_USER_HIDDEN_FIELD,
                    desired.user_hidden,
                )?;
            },
            ROW_STATE_FILTERED_FIELD => {
                replaced[1] = true;
                measure_optional_bool_field(
                    &mut total,
                    source,
                    field,
                    ROW_STATE_FILTERED_FIELD,
                    desired.filtered,
                )?;
            },
            ROW_STATE_PIVOT_HIDDEN_FIELD => {
                replaced[2] = true;
                measure_optional_bool_field(
                    &mut total,
                    source,
                    field,
                    ROW_STATE_PIVOT_HIDDEN_FIELD,
                    desired.pivot_hidden,
                )?;
            },
            _ => add_len(&mut total, field.end - field.start)?,
        }
        Ok(())
    })?;
    if !uid_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStateExtentArchive.RowOrColumnState.row_or_column_uid",
        ));
    }
    if !replaced[0] {
        if desired.user_hidden.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_bool(&mut total, ROW_STATE_USER_HIDDEN_FIELD, desired.user_hidden)?;
    }
    if !replaced[1] {
        if desired.filtered.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_bool(&mut total, ROW_STATE_FILTERED_FIELD, desired.filtered)?;
    }
    if !replaced[2] {
        if desired.pivot_hidden.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_bool(
            &mut total,
            ROW_STATE_PIVOT_HIDDEN_FIELD,
            desired.pivot_hidden,
        )?;
    }
    for (slot, desired_present) in [
        desired.user_hidden.is_some(),
        desired.filtered.is_some(),
        desired.pivot_hidden.is_some(),
    ]
    .into_iter()
    .enumerate()
    {
        if replaced[slot] && !desired_present {
            omitted_fields = omitted_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    context.source_message(source, total, omitted_fields, appended_fields, depth)?;
    Ok(total)
}

pub(super) fn measure_optional_bool(
    total: &mut usize,
    number: u32,
    value: Option<bool>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        add_len(total, varint_field_len(number, u64::from(value)))?;
    }
    Ok(())
}
