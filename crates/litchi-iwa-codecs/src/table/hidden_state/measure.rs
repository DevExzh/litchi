use super::{
    CandidateVerificationAccounting, DecodeError, FieldSpan, MeasureContext, ReferenceSnapshot,
    RewriteDesired, RewriteIndexPlan, RewriteKind, TABLE_INFO_HIDDEN_STATES_UUID_FIELD,
    TABLE_INFO_MODEL_FIELD, TABLE_INFO_VIEW_UIDS_FIELD, TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
    TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD, TABLE_MODEL_COLUMNS_FIELD,
    TABLE_MODEL_FILTERED_ROWS_FIELD, TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
    TABLE_MODEL_HIDDEN_ROWS_FIELD, TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD,
    TABLE_MODEL_ROW_FORMULA_OWNER_FIELD, TABLE_MODEL_ROWS_FIELD,
    TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD, TABLE_MODEL_USER_HIDDEN_ROWS_FIELD, TableInfoSnapshot,
    TableModelSnapshot, account_canonical_owner, add_len, canonical_owner_len,
    canonical_reference_len, canonical_uuid_len, field_bytes, for_each_field_for_emit,
    length_delimited_len, measure_extent_with_context, measure_optional_bool,
    measure_owner_with_context, measure_reference_payload_rewrite_with_context,
    measure_row_state_with_context, measure_uuid_payload_rewrite_with_context, new_match_marks,
    source_field_payload, source_reference_matches, source_uuid_matches, source_varint_matches,
    varint_field_len,
};

pub(super) fn measure_rewrite(
    source: &[u8],
    kind: RewriteKind,
    desired: &RewriteDesired,
    index_plan: &RewriteIndexPlan,
    max_fields: usize,
) -> Result<(usize, CandidateVerificationAccounting), DecodeError> {
    let mut matched = new_match_marks(index_plan)?;
    let mut verification = CandidateVerificationAccounting::default();
    let mut context = MeasureContext {
        verification: &mut verification,
        max_fields,
    };
    let output_bytes = match (kind, desired) {
        (RewriteKind::TableInfo, RewriteDesired::TableInfo(value)) => {
            measure_table_info(source, value, &mut context)
        },
        (RewriteKind::TableModel, RewriteDesired::TableModel(value)) => {
            measure_table_model(source, value, index_plan, &mut matched, &mut context)
        },
        (RewriteKind::HiddenStatesOwner, RewriteDesired::HiddenStatesOwner(value)) => {
            measure_owner_with_context(source, value, index_plan, &mut matched, 1, &mut context)
        },
        (RewriteKind::HiddenStateExtent, RewriteDesired::HiddenStateExtent(value)) => {
            measure_extent_with_context(source, value, index_plan, &mut matched, 1, &mut context)
        },
        (RewriteKind::RowOrColumnState, RewriteDesired::RowOrColumnState(value)) => {
            measure_row_state_with_context(source, value, 1, &mut context)
        },
        _ => Err(DecodeError::projection()),
    }?;
    Ok((output_bytes, verification))
}

fn measure_table_info(
    source: &[u8],
    desired: &TableInfoSnapshot,
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut model_seen = false;
    let mut view_seen = false;
    let mut hidden_seen = false;
    let mut omitted_fields = 0usize;
    let mut appended_fields = 0usize;
    for_each_field_for_emit(source, |field| {
        match field.number {
            TABLE_INFO_MODEL_FIELD => {
                if model_seen {
                    return Err(DecodeError::duplicate("TST.TableInfoArchive.tableModel"));
                }
                model_seen = true;
                if source_reference_matches(source, field, desired.table_model)? {
                    add_len(&mut total, field.end - field.start)?;
                    let payload = field_bytes(source, field)?;
                    context.retain(payload.len())?;
                    context.source_leaf(payload, 2)?;
                } else {
                    let payload = field_bytes(source, field)?;
                    let payload_len = measure_reference_payload_rewrite_with_context(
                        payload,
                        desired.table_model,
                        context,
                        2,
                    )?;
                    context.retain(payload_len)?;
                    add_len(
                        &mut total,
                        length_delimited_len(TABLE_INFO_MODEL_FIELD, payload_len)?,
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
                        add_len(&mut total, field.end - field.start)?;
                        context.source_leaf(field_bytes(source, field)?, 2)?;
                    } else {
                        let payload = field_bytes(source, field)?;
                        let payload_len = measure_reference_payload_rewrite_with_context(
                            payload, value, context, 2,
                        )?;
                        add_len(
                            &mut total,
                            length_delimited_len(TABLE_INFO_VIEW_UIDS_FIELD, payload_len)?,
                        )?;
                    }
                } else {
                    omitted_fields = omitted_fields
                        .checked_add(1)
                        .ok_or_else(DecodeError::projection)?;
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
                        add_len(&mut total, field.end - field.start)?;
                        context.source_leaf(field_bytes(source, field)?, 2)?;
                    } else {
                        let payload = field_bytes(source, field)?;
                        let payload_len =
                            measure_uuid_payload_rewrite_with_context(payload, value, context, 2)?;
                        add_len(
                            &mut total,
                            length_delimited_len(TABLE_INFO_HIDDEN_STATES_UUID_FIELD, payload_len)?,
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
    if !model_seen {
        return Err(DecodeError::missing("TST.TableInfoArchive.tableModel"));
    }
    if !hidden_seen && let Some(value) = desired.hidden_states_uuid {
        appended_fields = appended_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        context.canonical_uuid(value, 2)?;
        add_len(
            &mut total,
            length_delimited_len(
                TABLE_INFO_HIDDEN_STATES_UUID_FIELD,
                canonical_uuid_len(value),
            )?,
        )?;
    }
    if !view_seen && let Some(value) = desired.view_column_row_uids {
        appended_fields = appended_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        context.canonical_reference(value, 2)?;
        add_len(
            &mut total,
            length_delimited_len(TABLE_INFO_VIEW_UIDS_FIELD, canonical_reference_len(value))?,
        )?;
    }
    context.source_message(source, total, omitted_fields, appended_fields, 1)?;
    Ok(total)
}

fn measure_table_model(
    source: &[u8],
    desired: &TableModelSnapshot,
    index_plan: &RewriteIndexPlan,
    matched: &mut [u8],
    context: &mut MeasureContext<'_>,
) -> Result<usize, DecodeError> {
    let mut total = 0usize;
    let mut replaced = [false; 11];
    let mut omitted_fields = 0usize;
    let mut appended_fields = 0usize;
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
        let Some(slot) = slot else {
            return add_len(&mut total, field.end - field.start);
        };
        if replaced[slot] {
            return Err(DecodeError::duplicate(
                "TST.TableModelArchive.hidden-state field",
            ));
        }
        replaced[slot] = true;
        match field.number {
            TABLE_MODEL_ROWS_FIELD => measure_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_ROWS_FIELD,
                desired.number_of_rows,
            ),
            TABLE_MODEL_COLUMNS_FIELD => measure_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_COLUMNS_FIELD,
                desired.number_of_columns,
            ),
            TABLE_MODEL_HIDDEN_ROWS_FIELD => measure_optional_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_HIDDEN_ROWS_FIELD,
                desired.number_of_hidden_rows,
            ),
            TABLE_MODEL_HIDDEN_COLUMNS_FIELD => measure_optional_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
                desired.number_of_hidden_columns,
            ),
            TABLE_MODEL_FILTERED_ROWS_FIELD => measure_optional_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_FILTERED_ROWS_FIELD,
                desired.number_of_filtered_rows,
            ),
            TABLE_MODEL_USER_HIDDEN_ROWS_FIELD => measure_optional_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_USER_HIDDEN_ROWS_FIELD,
                desired.number_of_user_hidden_rows,
            ),
            TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD => measure_optional_u32_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
                desired.number_of_user_hidden_columns,
            ),
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD => measure_optional_reference_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
                desired.hidden_state_formula_owner_for_columns,
                context,
                2,
            ),
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD => measure_optional_reference_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
                desired.hidden_state_formula_owner_for_rows,
                context,
                2,
            ),
            TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD => measure_optional_reference_field(
                &mut total,
                source,
                field,
                TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
                desired.base_column_row_uids,
                context,
                2,
            ),
            TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD => {
                if let Some(owner) = desired.hidden_states_owner.as_ref() {
                    let payload = source_field_payload(source, field)?;
                    let payload_len = measure_owner_with_context(
                        payload, owner, index_plan, matched, 2, context,
                    )?;
                    context.candidate_owner_clone(owner)?;
                    add_len(
                        &mut total,
                        length_delimited_len(TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD, payload_len)?,
                    )?;
                }
                Ok(())
            },
            _ => Err(DecodeError::projection()),
        }
    })?;
    if !replaced[2] {
        if desired.number_of_hidden_rows.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_u32(
            &mut total,
            TABLE_MODEL_HIDDEN_ROWS_FIELD,
            desired.number_of_hidden_rows,
        )?;
    }
    if !replaced[3] {
        if desired.number_of_hidden_columns.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_u32(
            &mut total,
            TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
            desired.number_of_hidden_columns,
        )?;
    }
    if !replaced[4] {
        if desired.number_of_filtered_rows.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_u32(
            &mut total,
            TABLE_MODEL_FILTERED_ROWS_FIELD,
            desired.number_of_filtered_rows,
        )?;
    }
    if !replaced[5] {
        if desired.number_of_user_hidden_rows.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_u32(
            &mut total,
            TABLE_MODEL_USER_HIDDEN_ROWS_FIELD,
            desired.number_of_user_hidden_rows,
        )?;
    }
    if !replaced[6] {
        if desired.number_of_user_hidden_columns.is_some() {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
        measure_optional_u32(
            &mut total,
            TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
            desired.number_of_user_hidden_columns,
        )?;
    }
    if !replaced[7] {
        if let Some(reference) = desired.hidden_state_formula_owner_for_columns {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            context.canonical_reference(reference, 2)?;
            context.retain(canonical_reference_len(reference))?;
        }
        measure_optional_reference(
            &mut total,
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
            desired.hidden_state_formula_owner_for_columns,
        )?;
    }
    if !replaced[8] {
        if let Some(reference) = desired.hidden_state_formula_owner_for_rows {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            context.canonical_reference(reference, 2)?;
            context.retain(canonical_reference_len(reference))?;
        }
        measure_optional_reference(
            &mut total,
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
            desired.hidden_state_formula_owner_for_rows,
        )?;
    }
    if !replaced[9] {
        if let Some(reference) = desired.base_column_row_uids {
            appended_fields = appended_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            context.canonical_reference(reference, 2)?;
            context.retain(canonical_reference_len(reference))?;
        }
        measure_optional_reference(
            &mut total,
            TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
            desired.base_column_row_uids,
        )?;
    }
    if !replaced[10]
        && let Some(owner) = desired.hidden_states_owner.as_ref()
    {
        appended_fields = appended_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        account_canonical_owner(owner, context, 2)?;
        // A canonical owner appended to a table model bypasses the
        // source-owner measurement path. Account both the owner's own parse
        // vectors and the clone performed by `parse_table_model`.
        context.candidate_owner(owner, canonical_uuid_len(owner.owner_uid))?;
        context.candidate_owner_clone(owner)?;
        add_len(
            &mut total,
            length_delimited_len(
                TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD,
                canonical_owner_len(owner)?,
            )?,
        )?;
    } else if replaced[10] && desired.hidden_states_owner.is_none() {
        omitted_fields = omitted_fields
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
    }
    for (slot, desired_present) in [
        desired.number_of_hidden_rows.is_some(),
        desired.number_of_hidden_columns.is_some(),
        desired.number_of_filtered_rows.is_some(),
        desired.number_of_user_hidden_rows.is_some(),
        desired.number_of_user_hidden_columns.is_some(),
    ]
    .into_iter()
    .enumerate()
    {
        if replaced[slot + 2] && !desired_present {
            omitted_fields = omitted_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    for (slot, desired_present) in [
        desired.hidden_state_formula_owner_for_columns.is_some(),
        desired.hidden_state_formula_owner_for_rows.is_some(),
        desired.base_column_row_uids.is_some(),
    ]
    .into_iter()
    .enumerate()
    {
        if replaced[slot + 7] && !desired_present {
            omitted_fields = omitted_fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
        }
    }
    context.source_message(source, total, omitted_fields, appended_fields, 1)?;
    Ok(total)
}

fn measure_optional_u32(
    total: &mut usize,
    number: u32,
    value: Option<u32>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        add_len(total, varint_field_len(number, u64::from(value)))?;
    }
    Ok(())
}

fn measure_optional_reference(
    total: &mut usize,
    number: u32,
    value: Option<ReferenceSnapshot>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        add_len(
            total,
            length_delimited_len(number, canonical_reference_len(value))?,
        )?;
    }
    Ok(())
}

fn measure_u32_field(
    total: &mut usize,
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: u32,
) -> Result<(), DecodeError> {
    if source_varint_matches(source, field, u64::from(value))? {
        add_len(total, field.end - field.start)
    } else {
        add_len(total, varint_field_len(number, u64::from(value)))
    }
}

fn measure_optional_u32_field(
    total: &mut usize,
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<u32>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        measure_u32_field(total, source, field, number, value)?;
    }
    Ok(())
}

pub(super) fn measure_optional_bool_field(
    total: &mut usize,
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<bool>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        if source_varint_matches(source, field, u64::from(value))? {
            add_len(total, field.end - field.start)?;
        } else {
            measure_optional_bool(total, number, Some(value))?;
        }
    }
    Ok(())
}

fn measure_optional_reference_field(
    total: &mut usize,
    source: &[u8],
    field: FieldSpan,
    number: u32,
    value: Option<ReferenceSnapshot>,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        if source_reference_matches(source, field, value)? {
            add_len(total, field.end - field.start)?;
            context.source_leaf(field_bytes(source, field)?, depth)?;
            context.retain(field_bytes(source, field)?.len())?;
        } else {
            let payload = field_bytes(source, field)?;
            let payload_len =
                measure_reference_payload_rewrite_with_context(payload, value, context, depth)?;
            context.retain(payload_len)?;
            add_len(total, length_delimited_len(number, payload_len)?)?;
        }
    }
    Ok(())
}
