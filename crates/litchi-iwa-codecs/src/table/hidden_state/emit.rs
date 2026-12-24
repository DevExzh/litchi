use super::{
    DecodeError, EXTENT_BASE_STATES_FIELD, EXTENT_DIRECTION_FIELD, EXTENT_FILTER_SET_FIELD,
    EXTENT_NEEDS_FILTER_UPDATE_FIELD, EXTENT_UID_FIELD, HiddenStateExtentSnapshot,
    HiddenStatesOwnerSnapshot, HiddenStatesSnapshot, OWNER_STATES_FIELD, OWNER_UID_FIELD,
    ROW_STATE_FILTERED_FIELD, ROW_STATE_PIVOT_HIDDEN_FIELD, ROW_STATE_UID_FIELD,
    ROW_STATE_USER_HIDDEN_FIELD, RewriteDesired, RewriteIndexPlan, RewriteKind,
    RowOrColumnStateSnapshot, STATE_COLUMN_EXTENT_FIELD, STATE_ROW_EXTENT_FIELD, STATE_UID_FIELD,
    TABLE_INFO_HIDDEN_STATES_UUID_FIELD, TABLE_INFO_MODEL_FIELD, TABLE_INFO_VIEW_UIDS_FIELD,
    TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD, TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
    TABLE_MODEL_COLUMNS_FIELD, TABLE_MODEL_FILTERED_ROWS_FIELD, TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
    TABLE_MODEL_HIDDEN_ROWS_FIELD, TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD,
    TABLE_MODEL_ROW_FORMULA_OWNER_FIELD, TABLE_MODEL_ROWS_FIELD,
    TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD, TABLE_MODEL_USER_HIDDEN_ROWS_FIELD, TableInfoSnapshot,
    TableModelSnapshot, canonical_hidden_states_len, canonical_owner_len, canonical_reference,
    canonical_reference_len, canonical_row_state_len, canonical_uuid, emit_hidden_states_canonical,
    emit_length_delimited, emit_length_delimited_header, emit_optional_bool,
    emit_optional_bool_field_preserving, emit_optional_reference,
    emit_optional_reference_field_preserving, emit_optional_u32,
    emit_optional_u32_field_preserving, emit_owner_canonical, emit_reference_canonical,
    emit_reference_field_preserving, emit_row_state_canonical, emit_u32_field_preserving,
    emit_uuid_field_preserving, emit_varint_field, find_uid_index, for_each_field_for_emit,
    is_matched, mark_match, measure_extent, measure_hidden_states, measure_owner,
    measure_row_state, source_field_payload, source_reference_matches, source_uuid_matches,
    source_varint_matches, state_uid_from_payload,
};

pub(super) fn emit_rewrite(
    source: &[u8],
    kind: RewriteKind,
    desired: &RewriteDesired,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    match (kind, desired) {
        (RewriteKind::TableInfo, RewriteDesired::TableInfo(value)) => {
            emit_table_info(source, value, output)
        },
        (RewriteKind::TableModel, RewriteDesired::TableModel(value)) => {
            emit_table_model(source, value, index_plan, matched, output)
        },
        (RewriteKind::HiddenStatesOwner, RewriteDesired::HiddenStatesOwner(value)) => {
            emit_owner(source, value, index_plan, matched, output)
        },
        (RewriteKind::HiddenStateExtent, RewriteDesired::HiddenStateExtent(value)) => {
            emit_extent(source, value, index_plan, matched, output)
        },
        (RewriteKind::RowOrColumnState, RewriteDesired::RowOrColumnState(value)) => {
            emit_row_state(source, value, output)
        },
        _ => Err(DecodeError::projection()),
    }
}

fn emit_table_info(
    source: &[u8],
    desired: &TableInfoSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut model_seen = false;
    let mut hidden_seen = false;
    let mut view_seen = false;
    for_each_field_for_emit(source, |field| {
        match field.number {
            TABLE_INFO_MODEL_FIELD => {
                if model_seen {
                    return Err(DecodeError::duplicate("TST.TableInfoArchive.tableModel"));
                }
                model_seen = true;
                if source_reference_matches(source, field, desired.table_model)? {
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_reference_field_preserving(
                        source,
                        field,
                        TABLE_INFO_MODEL_FIELD,
                        desired.table_model,
                        output,
                    )?;
                }
            },
            TABLE_INFO_VIEW_UIDS_FIELD => {
                if view_seen {
                    return Err(DecodeError::duplicate(
                        "TST.TableInfoArchive.view_column_row_uids",
                    ));
                }
                view_seen = true;
                if let Some(value) = desired.view_column_row_uids {
                    if source_reference_matches(source, field, value)? {
                        output.extend_from_slice(&source[field.start..field.end]);
                    } else {
                        emit_reference_field_preserving(
                            source,
                            field,
                            TABLE_INFO_VIEW_UIDS_FIELD,
                            value,
                            output,
                        )?;
                    }
                }
            },
            TABLE_INFO_HIDDEN_STATES_UUID_FIELD => {
                if hidden_seen {
                    return Err(DecodeError::duplicate(
                        "TST.TableInfoArchive.hidden_states_uuid",
                    ));
                }
                hidden_seen = true;
                if let Some(value) = desired.hidden_states_uuid {
                    if source_uuid_matches(source, field, value)? {
                        output.extend_from_slice(&source[field.start..field.end]);
                    } else {
                        emit_uuid_field_preserving(
                            source,
                            field,
                            TABLE_INFO_HIDDEN_STATES_UUID_FIELD,
                            value,
                            output,
                        )?;
                    }
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
        Ok(())
    })?;
    if !model_seen {
        return Err(DecodeError::missing("TST.TableInfoArchive.tableModel"));
    }
    if !hidden_seen && desired.hidden_states_uuid.is_some() {
        let bytes = canonical_uuid(
            desired
                .hidden_states_uuid
                .ok_or_else(DecodeError::projection)?,
        )?;
        emit_length_delimited(TABLE_INFO_HIDDEN_STATES_UUID_FIELD, &bytes, output);
    }
    if !view_seen && let Some(value) = desired.view_column_row_uids {
        let bytes = canonical_reference(value)?;
        emit_length_delimited(TABLE_INFO_VIEW_UIDS_FIELD, &bytes, output);
    }
    Ok(())
}

fn emit_table_model(
    source: &[u8],
    desired: &TableModelSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut replaced = [false; 11];
    for_each_field_for_emit(source, |field| {
        let slot = match field.number {
            TABLE_MODEL_ROWS_FIELD => Some(0),
            TABLE_MODEL_COLUMNS_FIELD => Some(1),
            TABLE_MODEL_HIDDEN_ROWS_FIELD => Some(2),
            TABLE_MODEL_HIDDEN_COLUMNS_FIELD => Some(3),
            TABLE_MODEL_FILTERED_ROWS_FIELD => Some(4),
            TABLE_MODEL_USER_HIDDEN_ROWS_FIELD => Some(5),
            TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD => Some(6),
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD => Some(7),
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD => Some(8),
            TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD => Some(9),
            TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD => Some(10),
            _ => None,
        };
        if slot.is_none() {
            output.extend_from_slice(&source[field.start..field.end]);
            return Ok(());
        }
        let Some(slot) = slot else {
            return Err(DecodeError::projection());
        };
        if replaced[slot] {
            return Err(DecodeError::duplicate(
                "TST.TableModelArchive.hidden-state field",
            ));
        }
        replaced[slot] = true;
        match field.number {
            TABLE_MODEL_ROWS_FIELD => emit_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_ROWS_FIELD,
                desired.number_of_rows,
                output,
            )?,
            TABLE_MODEL_COLUMNS_FIELD => emit_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_COLUMNS_FIELD,
                desired.number_of_columns,
                output,
            )?,
            TABLE_MODEL_HIDDEN_ROWS_FIELD => emit_optional_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_HIDDEN_ROWS_FIELD,
                desired.number_of_hidden_rows,
                output,
            )?,
            TABLE_MODEL_HIDDEN_COLUMNS_FIELD => emit_optional_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
                desired.number_of_hidden_columns,
                output,
            )?,
            TABLE_MODEL_FILTERED_ROWS_FIELD => emit_optional_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_FILTERED_ROWS_FIELD,
                desired.number_of_filtered_rows,
                output,
            )?,
            TABLE_MODEL_USER_HIDDEN_ROWS_FIELD => emit_optional_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_USER_HIDDEN_ROWS_FIELD,
                desired.number_of_user_hidden_rows,
                output,
            )?,
            TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD => emit_optional_u32_field_preserving(
                source,
                field,
                TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
                desired.number_of_user_hidden_columns,
                output,
            )?,
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD => emit_optional_reference_field_preserving(
                source,
                field,
                TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
                desired.hidden_state_formula_owner_for_columns,
                output,
            )?,
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD => emit_optional_reference_field_preserving(
                source,
                field,
                TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
                desired.hidden_state_formula_owner_for_rows,
                output,
            )?,
            TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD => emit_optional_reference_field_preserving(
                source,
                field,
                TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
                desired.base_column_row_uids,
                output,
            )?,
            TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD => {
                if let Some(owner) = desired.hidden_states_owner.as_ref() {
                    let raw = source_field_payload(source, field)?;
                    let payload_len = measure_owner(raw, owner, index_plan, matched)?;
                    emit_length_delimited_header(
                        TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD,
                        payload_len,
                        output,
                    );
                    emit_owner(raw, owner, index_plan, matched, output)?;
                }
            },
            _ => unreachable!("selected model field"),
        }
        Ok(())
    })?;
    if !replaced[2] {
        emit_optional_u32(
            TABLE_MODEL_HIDDEN_ROWS_FIELD,
            desired.number_of_hidden_rows,
            output,
        );
    }
    if !replaced[3] {
        emit_optional_u32(
            TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
            desired.number_of_hidden_columns,
            output,
        );
    }
    if !replaced[4] {
        emit_optional_u32(
            TABLE_MODEL_FILTERED_ROWS_FIELD,
            desired.number_of_filtered_rows,
            output,
        );
    }
    if !replaced[5] {
        emit_optional_u32(
            TABLE_MODEL_USER_HIDDEN_ROWS_FIELD,
            desired.number_of_user_hidden_rows,
            output,
        );
    }
    if !replaced[6] {
        emit_optional_u32(
            TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
            desired.number_of_user_hidden_columns,
            output,
        );
    }
    if !replaced[7] {
        emit_optional_reference(
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
            desired.hidden_state_formula_owner_for_columns,
            output,
        )?;
    }
    if !replaced[8] {
        emit_optional_reference(
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
            desired.hidden_state_formula_owner_for_rows,
            output,
        )?;
    }
    if !replaced[9] {
        emit_optional_reference(
            TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
            desired.base_column_row_uids,
            output,
        )?;
    }
    if !replaced[10]
        && let Some(owner) = desired.hidden_states_owner.as_ref()
    {
        let payload_len = canonical_owner_len(owner)?;
        emit_length_delimited_header(TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD, payload_len, output);
        emit_owner_canonical(owner, output)?;
    }
    Ok(())
}

fn emit_owner(
    source: &[u8],
    desired: &HiddenStatesOwnerSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut owner_seen = false;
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
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_uuid_field_preserving(
                        source,
                        field,
                        OWNER_UID_FIELD,
                        desired.owner_uid,
                        output,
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
                    let payload_len = measure_hidden_states(payload, state, index_plan, matched)?;
                    emit_length_delimited_header(OWNER_STATES_FIELD, payload_len, output);
                    emit_hidden_states_from_source(
                        payload,
                        state,
                        payload_len,
                        index_plan,
                        matched,
                        output,
                    )?;
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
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
            let payload_len = canonical_hidden_states_len(state)?;
            emit_length_delimited_header(OWNER_STATES_FIELD, payload_len, output);
            emit_hidden_states_canonical(state, output)?;
        }
    }
    Ok(())
}

fn emit_extent(
    source: &[u8],
    desired: &HiddenStateExtentSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut uid_seen = false;
    let mut direction_seen = false;
    let mut needs_filter_seen = false;
    let mut filter_set_seen = false;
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
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_uuid_field_preserving(
                        source,
                        field,
                        EXTENT_UID_FIELD,
                        desired.hidden_state_extent_uid,
                        output,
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
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_varint_field(
                        EXTENT_DIRECTION_FIELD,
                        desired.direction.native_value() as u64,
                        output,
                    );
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
                    let payload_len = measure_row_state(payload, state)?;
                    emit_length_delimited_header(EXTENT_BASE_STATES_FIELD, payload_len, output);
                    emit_row_state(payload, state, output)?;
                }
            },
            EXTENT_NEEDS_FILTER_UPDATE_FIELD => {
                needs_filter_seen = true;
                emit_optional_bool_field_preserving(
                    source,
                    field,
                    EXTENT_NEEDS_FILTER_UPDATE_FIELD,
                    desired.needs_to_update_filter_set_for_import,
                    output,
                )?;
            },
            EXTENT_FILTER_SET_FIELD => {
                filter_set_seen = true;
                if let Some(reference) = desired.filter_set {
                    if source_reference_matches(source, field, reference)? {
                        output.extend_from_slice(&source[field.start..field.end]);
                    } else {
                        emit_reference_field_preserving(
                            source,
                            field,
                            EXTENT_FILTER_SET_FIELD,
                            reference,
                            output,
                        )?;
                    }
                }
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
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
            let payload_len = canonical_row_state_len(state)?;
            emit_length_delimited_header(EXTENT_BASE_STATES_FIELD, payload_len, output);
            emit_row_state_canonical(state, output)?;
        }
    }
    if !needs_filter_seen && let Some(value) = desired.needs_to_update_filter_set_for_import {
        emit_optional_bool(EXTENT_NEEDS_FILTER_UPDATE_FIELD, Some(value), output);
    }
    if !filter_set_seen && let Some(reference) = desired.filter_set {
        let payload_len = canonical_reference_len(reference);
        emit_length_delimited_header(EXTENT_FILTER_SET_FIELD, payload_len, output);
        emit_reference_canonical(reference, output);
    }
    Ok(())
}

fn emit_row_state(
    source: &[u8],
    desired: &RowOrColumnStateSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let mut uid_seen = false;
    let mut replaced = [false; 3];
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
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_uuid_field_preserving(
                        source,
                        field,
                        ROW_STATE_UID_FIELD,
                        desired.row_or_column_uid,
                        output,
                    )?;
                }
            },
            ROW_STATE_USER_HIDDEN_FIELD => {
                replaced[0] = true;
                emit_optional_bool_field_preserving(
                    source,
                    field,
                    ROW_STATE_USER_HIDDEN_FIELD,
                    desired.user_hidden,
                    output,
                )?;
            },
            ROW_STATE_FILTERED_FIELD => {
                replaced[1] = true;
                emit_optional_bool_field_preserving(
                    source,
                    field,
                    ROW_STATE_FILTERED_FIELD,
                    desired.filtered,
                    output,
                )?;
            },
            ROW_STATE_PIVOT_HIDDEN_FIELD => {
                replaced[2] = true;
                emit_optional_bool_field_preserving(
                    source,
                    field,
                    ROW_STATE_PIVOT_HIDDEN_FIELD,
                    desired.pivot_hidden,
                    output,
                )?;
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
        }
        Ok(())
    })?;
    if !uid_seen {
        return Err(DecodeError::missing(
            "TST.HiddenStateExtentArchive.RowOrColumnState.row_or_column_uid",
        ));
    }
    if !replaced[0] {
        emit_optional_bool(ROW_STATE_USER_HIDDEN_FIELD, desired.user_hidden, output);
    }
    if !replaced[1] {
        emit_optional_bool(ROW_STATE_FILTERED_FIELD, desired.filtered, output);
    }
    if !replaced[2] {
        emit_optional_bool(ROW_STATE_PIVOT_HIDDEN_FIELD, desired.pivot_hidden, output);
    }
    Ok(())
}

fn emit_hidden_states_from_source(
    source: &[u8],
    desired: &HiddenStatesSnapshot,
    expected_size: usize,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let start = output.len();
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
                    output.extend_from_slice(&source[field.start..field.end]);
                } else {
                    emit_uuid_field_preserving(
                        source,
                        field,
                        STATE_UID_FIELD,
                        desired.hidden_states_uid,
                        output,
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
                let bytes = source_field_payload(source, field)?;
                let payload_len = measure_extent(
                    bytes,
                    desired.column_hidden_state_extent(),
                    index_plan,
                    matched,
                )?;
                emit_length_delimited_header(STATE_COLUMN_EXTENT_FIELD, payload_len, output);
                emit_extent(
                    bytes,
                    desired.column_hidden_state_extent(),
                    index_plan,
                    matched,
                    output,
                )?;
            },
            STATE_ROW_EXTENT_FIELD => {
                if row_seen {
                    return Err(DecodeError::duplicate(
                        "TST.HiddenStatesArchive.row_hidden_state_extent",
                    ));
                }
                row_seen = true;
                let bytes = source_field_payload(source, field)?;
                let payload_len = measure_extent(
                    bytes,
                    desired.row_hidden_state_extent(),
                    index_plan,
                    matched,
                )?;
                emit_length_delimited_header(STATE_ROW_EXTENT_FIELD, payload_len, output);
                emit_extent(
                    bytes,
                    desired.row_hidden_state_extent(),
                    index_plan,
                    matched,
                    output,
                )?;
            },
            _ => output.extend_from_slice(&source[field.start..field.end]),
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
    let written = output
        .len()
        .checked_sub(start)
        .ok_or_else(DecodeError::projection)?;
    if written != expected_size {
        return Err(DecodeError::projection());
    }
    Ok(())
}
