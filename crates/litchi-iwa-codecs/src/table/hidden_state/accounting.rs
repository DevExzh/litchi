use super::{
    DecodeError, FieldSpan, HiddenStateExtentSnapshot, HiddenStatesOwnerSnapshot,
    HiddenStatesSnapshot, ParsedHiddenStates, ParsedState, ReferenceSnapshot,
    RowOrColumnStateSnapshot, UuidSnapshot, canonical_extent_len, canonical_hidden_states_len,
    canonical_owner_len, canonical_reference_len, canonical_row_state_len, canonical_uuid_len,
    child_depth, read_varint, size_of,
};

#[derive(Debug, Clone, Copy, Default)]
pub(super) struct DesiredAccounting {
    pub(super) states: usize,
    pub(super) owned_bytes: usize,
    pub(super) allocations: usize,
    pub(super) match_bytes: usize,
    pub(super) match_allocations: usize,
    pub(super) match_work_bytes: usize,
}

/// Accounting for the second, strict pass over the bytes emitted by a
/// prepared rewrite.  The pass uses the same bounded wire walker as source
/// decoding, so its vector growth is calculated from each candidate message
/// shape instead of being covered by an output-size multiplier.
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct CandidateVerificationAccounting {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl CandidateVerificationAccounting {
    fn message(
        &mut self,
        bytes: usize,
        fields: usize,
        depth: u32,
        max_fields: usize,
    ) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(fields)
            .ok_or_else(DecodeError::projection)?;
        self.work_bytes = self
            .work_bytes
            .checked_add(bytes.checked_mul(2).ok_or_else(DecodeError::projection)?)
            .ok_or_else(DecodeError::projection)?;
        self.max_depth = self.max_depth.max(depth);

        // Keep this in lockstep with `scan_fields`: the initial reserve is
        // derived from message bytes, and subsequent reserves double the
        // current capacity until all fields fit.
        let mut length = 0usize;
        let mut capacity = (bytes / 2).min(max_fields).min(32);
        if capacity != 0 {
            self.allocation(
                capacity
                    .checked_mul(size_of::<FieldSpan>())
                    .ok_or_else(DecodeError::projection)?,
            )?;
        }
        while length < fields {
            if length == capacity {
                let remaining = max_fields.saturating_sub(length).max(1);
                let additional = capacity.max(1).min(remaining);
                self.allocation(
                    additional
                        .checked_mul(size_of::<FieldSpan>())
                        .ok_or_else(DecodeError::projection)?,
                )?;
                capacity = capacity
                    .checked_add(additional)
                    .ok_or_else(DecodeError::projection)?;
            }
            length = length.checked_add(1).ok_or_else(DecodeError::projection)?;
        }
        Ok(())
    }

    pub(super) fn allocation(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.allocations = self
            .allocations
            .checked_add(1)
            .ok_or_else(DecodeError::projection)?;
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::projection)?;
        Ok(())
    }

    pub(super) fn retain(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.retained_bytes = self
            .retained_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::projection)?;
        Ok(())
    }

    pub(super) fn candidate_extent(
        &mut self,
        value: &HiddenStateExtentSnapshot,
    ) -> Result<(), DecodeError> {
        let length = value.base_hidden_states.len();
        if length != 0 {
            let bytes = length
                .checked_mul(size_of::<ParsedState<'static>>())
                .ok_or_else(DecodeError::projection)?;
            self.allocation(bytes)?;
        }
        let uid_index_bytes = length
            .checked_mul(size_of::<UuidSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        // The duplicate checker and final owned snapshot vector both charge
        // an allocation for an empty collection as well.
        self.allocation(uid_index_bytes)?;
        let snapshot_bytes = length
            .checked_mul(size_of::<RowOrColumnStateSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        self.allocation(snapshot_bytes)?;
        Ok(())
    }

    pub(super) fn candidate_hidden_states(
        &mut self,
        value: &HiddenStatesSnapshot,
    ) -> Result<(), DecodeError> {
        self.candidate_clone_extent(value.column_hidden_state_extent())?;
        self.candidate_clone_extent(value.row_hidden_state_extent())
    }

    pub(super) fn candidate_owner(
        &mut self,
        value: &HiddenStatesOwnerSnapshot,
        owner_uid_bytes: usize,
    ) -> Result<(), DecodeError> {
        self.retain(owner_uid_bytes)?;
        let length = value.hidden_states.len();
        if length != 0 {
            let bytes = length
                .checked_mul(size_of::<ParsedHiddenStates<'static>>())
                .ok_or_else(DecodeError::projection)?;
            self.allocation(bytes)?;
        }
        // The duplicate checker and final owned snapshot vector both charge
        // an allocation for an empty collection as well.
        let uid_index_bytes = length
            .checked_mul(size_of::<UuidSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        self.allocation(uid_index_bytes)?;
        let snapshot_bytes = length
            .checked_mul(size_of::<HiddenStatesSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        self.allocation(snapshot_bytes)?;
        for hidden_states in &value.hidden_states {
            self.candidate_hidden_states(hidden_states)?;
        }
        Ok(())
    }

    pub(super) fn candidate_owner_clone(
        &mut self,
        value: &HiddenStatesOwnerSnapshot,
    ) -> Result<(), DecodeError> {
        for hidden_states in &value.hidden_states {
            self.candidate_clone_extent(hidden_states.column_hidden_state_extent())?;
            self.candidate_clone_extent(hidden_states.row_hidden_state_extent())?;
        }
        Ok(())
    }

    fn candidate_clone_extent(
        &mut self,
        value: &HiddenStateExtentSnapshot,
    ) -> Result<(), DecodeError> {
        let bytes = value
            .base_hidden_states
            .len()
            .checked_mul(size_of::<RowOrColumnStateSnapshot>())
            .ok_or_else(DecodeError::projection)?;
        if bytes != 0 {
            self.allocation(bytes)?;
            self.retain(bytes)?;
        }
        Ok(())
    }
}

pub(super) struct MeasureContext<'accounting> {
    pub(super) verification: &'accounting mut CandidateVerificationAccounting,
    pub(super) max_fields: usize,
}

impl MeasureContext<'_> {
    fn message(&mut self, bytes: usize, fields: usize, depth: u32) -> Result<(), DecodeError> {
        self.verification
            .message(bytes, fields, depth, self.max_fields)
    }

    pub(super) fn source_message(
        &mut self,
        source: &[u8],
        bytes: usize,
        omitted_fields: usize,
        appended_fields: usize,
        depth: u32,
    ) -> Result<(), DecodeError> {
        let fields = count_message_fields(source)?
            .checked_sub(omitted_fields)
            .ok_or_else(DecodeError::projection)?
            .checked_add(appended_fields)
            .ok_or_else(DecodeError::projection)?;
        self.message(bytes, fields, depth)
    }

    pub(super) fn source_leaf(&mut self, source: &[u8], depth: u32) -> Result<(), DecodeError> {
        self.source_message(source, source.len(), 0, 0, depth)
    }

    pub(super) fn retain(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.verification.retain(bytes)
    }

    pub(super) fn candidate_extent(
        &mut self,
        value: &HiddenStateExtentSnapshot,
    ) -> Result<(), DecodeError> {
        self.verification.candidate_extent(value)
    }

    pub(super) fn candidate_hidden_states(
        &mut self,
        value: &HiddenStatesSnapshot,
    ) -> Result<(), DecodeError> {
        self.verification.candidate_hidden_states(value)
    }

    pub(super) fn candidate_owner(
        &mut self,
        value: &HiddenStatesOwnerSnapshot,
        owner_uid_bytes: usize,
    ) -> Result<(), DecodeError> {
        self.verification.candidate_owner(value, owner_uid_bytes)
    }

    pub(super) fn candidate_owner_clone(
        &mut self,
        value: &HiddenStatesOwnerSnapshot,
    ) -> Result<(), DecodeError> {
        self.verification.candidate_owner_clone(value)
    }

    pub(super) fn canonical_uuid(
        &mut self,
        value: UuidSnapshot,
        depth: u32,
    ) -> Result<(), DecodeError> {
        self.message(canonical_uuid_len(value), 2, depth)
    }

    pub(super) fn canonical_reference(
        &mut self,
        value: ReferenceSnapshot,
        depth: u32,
    ) -> Result<(), DecodeError> {
        let fields = 1
            + usize::from(value.deprecated_type.is_some())
            + usize::from(value.deprecated_is_external.is_some());
        self.message(canonical_reference_len(value), fields, depth)
    }
}

fn count_message_fields(source: &[u8]) -> Result<usize, DecodeError> {
    fn count_until(
        source: &[u8],
        offset: &mut usize,
        closing_number: Option<u32>,
    ) -> Result<usize, DecodeError> {
        let mut count = 0usize;
        loop {
            if *offset == source.len() {
                if closing_number.is_some() {
                    return Err(buffa::DecodeError::UnexpectedEof.into());
                }
                return Ok(count);
            }
            let key = read_varint(source, offset)?;
            if !key.canonical {
                return Err(DecodeError::noncanonical("protobuf field key"));
            }
            let raw =
                u32::try_from(key.value).map_err(|_| buffa::DecodeError::InvalidFieldNumber)?;
            let number = raw >> 3;
            let wire =
                u8::try_from(raw & 7).map_err(|_| buffa::DecodeError::InvalidWireType(raw & 7))?;
            if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
                return Err(buffa::DecodeError::InvalidFieldNumber.into());
            }
            if wire == 4 {
                if closing_number == Some(number) {
                    return count.checked_add(1).ok_or_else(DecodeError::projection);
                }
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            }
            count = count.checked_add(1).ok_or_else(DecodeError::projection)?;
            match wire {
                0 => {
                    let _ = read_varint(source, offset)?;
                },
                1 => {
                    let end = offset.checked_add(8).ok_or_else(DecodeError::projection)?;
                    if end > source.len() {
                        return Err(buffa::DecodeError::UnexpectedEof.into());
                    }
                    *offset = end;
                },
                2 => {
                    let length = read_varint(source, offset)?;
                    let length = usize::try_from(length.value)
                        .map_err(|_| buffa::DecodeError::MessageTooLarge)?;
                    let end = offset
                        .checked_add(length)
                        .ok_or_else(DecodeError::projection)?;
                    if end > source.len() {
                        return Err(buffa::DecodeError::UnexpectedEof.into());
                    }
                    *offset = end;
                },
                3 => {
                    count = count
                        .checked_add(count_until(source, offset, Some(number))?)
                        .ok_or_else(DecodeError::projection)?;
                },
                5 => {
                    let end = offset.checked_add(4).ok_or_else(DecodeError::projection)?;
                    if end > source.len() {
                        return Err(buffa::DecodeError::UnexpectedEof.into());
                    }
                    *offset = end;
                },
                _ => return Err(buffa::DecodeError::InvalidWireType(u32::from(wire)).into()),
            }
        }
    }

    let mut offset = 0;
    count_until(source, &mut offset, None)
}

pub(super) fn account_canonical_row_state(
    value: &RowOrColumnStateSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<(), DecodeError> {
    let fields = 1
        + usize::from(value.user_hidden.is_some())
        + usize::from(value.filtered.is_some())
        + usize::from(value.pivot_hidden.is_some());
    context.message(canonical_row_state_len(value)?, fields, depth)?;
    context.canonical_uuid(value.row_or_column_uid, child_depth(depth)?)
}

fn account_canonical_extent(
    value: &HiddenStateExtentSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<(), DecodeError> {
    let fields = 2
        + value.base_hidden_states.len()
        + usize::from(value.needs_to_update_filter_set_for_import.is_some())
        + usize::from(value.filter_set.is_some());
    context.message(canonical_extent_len(value)?, fields, depth)?;
    context.canonical_uuid(value.hidden_state_extent_uid, child_depth(depth)?)?;
    for state in &value.base_hidden_states {
        account_canonical_row_state(state, context, child_depth(depth)?)?;
    }
    if let Some(reference) = value.filter_set {
        context.canonical_reference(reference, child_depth(depth)?)?;
    }
    // An appended extent is parsed by the candidate verification pass just
    // like a source extent.  Its repeated-state vectors therefore need the
    // same bounded allocation accounting as `measure_extent_with_context`,
    // which is entered for source-matched extents.
    context.candidate_extent(value)?;
    Ok(())
}

pub(super) fn account_canonical_hidden_states(
    value: &HiddenStatesSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<(), DecodeError> {
    context.message(canonical_hidden_states_len(value)?, 3, depth)?;
    context.canonical_uuid(value.hidden_states_uid, child_depth(depth)?)?;
    account_canonical_extent(
        value.column_hidden_state_extent(),
        context,
        child_depth(depth)?,
    )?;
    account_canonical_extent(
        value.row_hidden_state_extent(),
        context,
        child_depth(depth)?,
    )?;
    Ok(())
}

pub(super) fn account_canonical_owner(
    value: &HiddenStatesOwnerSnapshot,
    context: &mut MeasureContext<'_>,
    depth: u32,
) -> Result<(), DecodeError> {
    let fields = 1usize
        .checked_add(value.hidden_states.len())
        .ok_or_else(DecodeError::projection)?;
    context.message(canonical_owner_len(value)?, fields, depth)?;
    context.canonical_uuid(value.owner_uid, child_depth(depth)?)?;
    for state in &value.hidden_states {
        account_canonical_hidden_states(state, context, child_depth(depth)?)?;
    }
    Ok(())
}
