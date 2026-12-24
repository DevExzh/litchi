use super::{
    DecodeError, EXTENT_BASE_STATES_FIELD, EXTENT_DIRECTION_FIELD, EXTENT_FILTER_SET_FIELD,
    EXTENT_NEEDS_FILTER_UPDATE_FIELD, EXTENT_UID_FIELD, HiddenStateExtentSnapshot,
    HiddenStatesOwnerSnapshot, HiddenStatesSnapshot, OWNER_STATES_FIELD, OWNER_UID_FIELD,
    REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, ROW_STATE_FILTERED_FIELD, ROW_STATE_PIVOT_HIDDEN_FIELD,
    ROW_STATE_UID_FIELD, ROW_STATE_USER_HIDDEN_FIELD, ReferenceSnapshot, RowOrColumnStateSnapshot,
    STATE_COLUMN_EXTENT_FIELD, STATE_ROW_EXTENT_FIELD, STATE_UID_FIELD, UUID_LOWER_FIELD,
    UUID_UPPER_FIELD, UuidSnapshot, varint_len,
};

pub(super) fn add_len(total: &mut usize, value: usize) -> Result<(), DecodeError> {
    *total = total
        .checked_add(value)
        .ok_or_else(DecodeError::projection)?;
    Ok(())
}

pub(super) fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

pub(super) fn length_delimited_len(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let payload_len = u64::try_from(payload_len).map_err(|_| DecodeError::projection())?;
    Ok(varint_len((u64::from(number) << 3) | 2) + varint_len(payload_len) + payload_len as usize)
}

pub(super) fn canonical_uuid_len(value: UuidSnapshot) -> usize {
    varint_field_len(UUID_LOWER_FIELD, value.lower)
        + varint_field_len(UUID_UPPER_FIELD, value.upper)
}

pub(super) fn canonical_reference_len(value: ReferenceSnapshot) -> usize {
    let mut total = varint_field_len(REFERENCE_IDENTIFIER_FIELD, value.identifier.get());
    if let Some(deprecated_type) = value.deprecated_type {
        total += varint_field_len(
            REFERENCE_DEPRECATED_TYPE_FIELD,
            deprecated_type as i64 as u64,
        );
    }
    if let Some(external) = value.deprecated_is_external {
        total += varint_field_len(REFERENCE_DEPRECATED_EXTERNAL_FIELD, u64::from(external));
    }
    total
}

pub(super) fn canonical_row_state_len(
    value: &RowOrColumnStateSnapshot,
) -> Result<usize, DecodeError> {
    let mut total = length_delimited_len(
        ROW_STATE_UID_FIELD,
        canonical_uuid_len(value.row_or_column_uid),
    )?;
    if let Some(user_hidden) = value.user_hidden {
        add_len(
            &mut total,
            varint_field_len(ROW_STATE_USER_HIDDEN_FIELD, u64::from(user_hidden)),
        )?;
    }
    if let Some(filtered) = value.filtered {
        add_len(
            &mut total,
            varint_field_len(ROW_STATE_FILTERED_FIELD, u64::from(filtered)),
        )?;
    }
    if let Some(pivot_hidden) = value.pivot_hidden {
        add_len(
            &mut total,
            varint_field_len(ROW_STATE_PIVOT_HIDDEN_FIELD, u64::from(pivot_hidden)),
        )?;
    }
    Ok(total)
}

pub(super) fn canonical_extent_len(
    value: &HiddenStateExtentSnapshot,
) -> Result<usize, DecodeError> {
    let mut total = length_delimited_len(
        EXTENT_UID_FIELD,
        canonical_uuid_len(value.hidden_state_extent_uid),
    )?;
    for state in &value.base_hidden_states {
        add_len(
            &mut total,
            length_delimited_len(EXTENT_BASE_STATES_FIELD, canonical_row_state_len(state)?)?,
        )?;
    }
    add_len(
        &mut total,
        varint_field_len(
            EXTENT_DIRECTION_FIELD,
            value.direction.native_value() as u64,
        ),
    )?;
    if let Some(value) = value.needs_to_update_filter_set_for_import {
        add_len(
            &mut total,
            varint_field_len(EXTENT_NEEDS_FILTER_UPDATE_FIELD, u64::from(value)),
        )?;
    }
    if let Some(filter_set) = value.filter_set {
        add_len(
            &mut total,
            length_delimited_len(EXTENT_FILTER_SET_FIELD, canonical_reference_len(filter_set))?,
        )?;
    }
    Ok(total)
}

pub(super) fn canonical_hidden_states_len(
    value: &HiddenStatesSnapshot,
) -> Result<usize, DecodeError> {
    let mut total =
        length_delimited_len(STATE_UID_FIELD, canonical_uuid_len(value.hidden_states_uid))?;
    add_len(
        &mut total,
        length_delimited_len(
            STATE_COLUMN_EXTENT_FIELD,
            canonical_extent_len(value.column_hidden_state_extent())?,
        )?,
    )?;
    add_len(
        &mut total,
        length_delimited_len(
            STATE_ROW_EXTENT_FIELD,
            canonical_extent_len(value.row_hidden_state_extent())?,
        )?,
    )?;
    Ok(total)
}

pub(super) fn canonical_owner_len(value: &HiddenStatesOwnerSnapshot) -> Result<usize, DecodeError> {
    let mut total = length_delimited_len(OWNER_UID_FIELD, canonical_uuid_len(value.owner_uid))?;
    for hidden_states in &value.hidden_states {
        add_len(
            &mut total,
            length_delimited_len(
                OWNER_STATES_FIELD,
                canonical_hidden_states_len(hidden_states)?,
            )?,
        )?;
    }
    Ok(total)
}

fn emit_uuid_canonical(value: UuidSnapshot, output: &mut Vec<u8>) {
    emit_varint_field(UUID_LOWER_FIELD, value.lower, output);
    emit_varint_field(UUID_UPPER_FIELD, value.upper, output);
}

pub(super) fn emit_reference_canonical(value: ReferenceSnapshot, output: &mut Vec<u8>) {
    emit_varint_field(REFERENCE_IDENTIFIER_FIELD, value.identifier.get(), output);
    if let Some(deprecated_type) = value.deprecated_type {
        emit_varint_field(
            REFERENCE_DEPRECATED_TYPE_FIELD,
            deprecated_type as i64 as u64,
            output,
        );
    }
    if let Some(external) = value.deprecated_is_external {
        emit_optional_bool(REFERENCE_DEPRECATED_EXTERNAL_FIELD, Some(external), output);
    }
}

pub(super) fn emit_row_state_canonical(
    value: &RowOrColumnStateSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let payload_len = canonical_uuid_len(value.row_or_column_uid);
    emit_length_delimited_header(ROW_STATE_UID_FIELD, payload_len, output);
    emit_uuid_canonical(value.row_or_column_uid, output);
    emit_optional_bool(ROW_STATE_USER_HIDDEN_FIELD, value.user_hidden, output);
    emit_optional_bool(ROW_STATE_FILTERED_FIELD, value.filtered, output);
    emit_optional_bool(ROW_STATE_PIVOT_HIDDEN_FIELD, value.pivot_hidden, output);
    Ok(())
}

fn emit_extent_canonical(
    value: &HiddenStateExtentSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let uid_len = canonical_uuid_len(value.hidden_state_extent_uid);
    emit_length_delimited_header(EXTENT_UID_FIELD, uid_len, output);
    emit_uuid_canonical(value.hidden_state_extent_uid, output);
    for state in &value.base_hidden_states {
        let state_len = canonical_row_state_len(state)?;
        emit_length_delimited_header(EXTENT_BASE_STATES_FIELD, state_len, output);
        emit_row_state_canonical(state, output)?;
    }
    emit_varint_field(
        EXTENT_DIRECTION_FIELD,
        value.direction.native_value() as u64,
        output,
    );
    emit_optional_bool(
        EXTENT_NEEDS_FILTER_UPDATE_FIELD,
        value.needs_to_update_filter_set_for_import,
        output,
    );
    if let Some(reference) = value.filter_set {
        let reference_len = canonical_reference_len(reference);
        emit_length_delimited_header(EXTENT_FILTER_SET_FIELD, reference_len, output);
        emit_reference_canonical(reference, output);
    }
    Ok(())
}

pub(super) fn emit_hidden_states_canonical(
    value: &HiddenStatesSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let uid_len = canonical_uuid_len(value.hidden_states_uid);
    emit_length_delimited_header(STATE_UID_FIELD, uid_len, output);
    emit_uuid_canonical(value.hidden_states_uid, output);
    let column_len = canonical_extent_len(value.column_hidden_state_extent())?;
    emit_length_delimited_header(STATE_COLUMN_EXTENT_FIELD, column_len, output);
    emit_extent_canonical(value.column_hidden_state_extent(), output)?;
    let row_len = canonical_extent_len(value.row_hidden_state_extent())?;
    emit_length_delimited_header(STATE_ROW_EXTENT_FIELD, row_len, output);
    emit_extent_canonical(value.row_hidden_state_extent(), output)?;
    Ok(())
}

pub(super) fn emit_owner_canonical(
    value: &HiddenStatesOwnerSnapshot,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    let uid_len = canonical_uuid_len(value.owner_uid);
    emit_length_delimited_header(OWNER_UID_FIELD, uid_len, output);
    emit_uuid_canonical(value.owner_uid, output);
    for state in &value.hidden_states {
        let state_len = canonical_hidden_states_len(state)?;
        emit_length_delimited_header(OWNER_STATES_FIELD, state_len, output);
        emit_hidden_states_canonical(state, output)?;
    }
    Ok(())
}

pub(super) fn canonical_uuid(value: UuidSnapshot) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let size = canonical_uuid_len(value);
    output
        .try_reserve_exact(size)
        .map_err(|_| DecodeError::allocation(size))?;
    emit_uuid_canonical(value, &mut output);
    Ok(output)
}

pub(super) fn canonical_reference(value: ReferenceSnapshot) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let size = canonical_reference_len(value);
    output
        .try_reserve_exact(size)
        .map_err(|_| DecodeError::allocation(size))?;
    emit_reference_canonical(value, &mut output);
    Ok(output)
}

#[cfg(test)]
pub(super) fn canonical_owner(value: &HiddenStatesOwnerSnapshot) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    let size = canonical_owner_len(value)?;
    output
        .try_reserve_exact(size)
        .map_err(|_| DecodeError::allocation(size))?;
    emit_owner_canonical(value, &mut output)?;
    Ok(output)
}

pub(super) fn emit_varint_field(number: u32, value: u64, output: &mut Vec<u8>) {
    encode_varint((u64::from(number)) << 3, output);
    encode_varint(value, output);
}
pub(super) fn emit_optional_u32(number: u32, value: Option<u32>, output: &mut Vec<u8>) {
    if let Some(value) = value {
        emit_varint_field(number, u64::from(value), output);
    }
}
pub(super) fn emit_optional_bool(number: u32, value: Option<bool>, output: &mut Vec<u8>) {
    if let Some(value) = value {
        emit_varint_field(number, u64::from(value), output);
    }
}
pub(super) fn emit_optional_reference(
    number: u32,
    value: Option<ReferenceSnapshot>,
    output: &mut Vec<u8>,
) -> Result<(), DecodeError> {
    if let Some(value) = value {
        emit_length_delimited(number, &canonical_reference(value)?, output);
    }
    Ok(())
}
pub(super) fn emit_length_delimited(number: u32, payload: &[u8], output: &mut Vec<u8>) {
    emit_length_delimited_header(number, payload.len(), output);
    output.extend_from_slice(payload);
}
pub(super) fn emit_length_delimited_header(number: u32, payload_len: usize, output: &mut Vec<u8>) {
    encode_varint((u64::from(number) << 3) | 2, output);
    encode_varint(payload_len as u64, output);
}
pub(super) fn encode_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 128 {
        output.push(((value as u8) & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
