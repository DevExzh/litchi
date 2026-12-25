use super::{
    DecodeError, DecodeLimit, DecodeOptions, FieldAction, WorkBudget, append_varint, begin_scan,
    contains_u32, copy_bytes, finish_scan, rewrite_length_delimited_path, rewrite_message, wire,
};

pub(super) fn rewrite_formula_owner_cell_edges_inner(
    source: &[u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let mut removed_values = 0usize;
    let mut leaf = |expanded_edges: &[u8], work: &mut WorkBudget| {
        let (rewritten, removed) =
            prune_expanded_edges(expanded_edges, removed_internal_owner_ids, options, work)?;
        removed_values = removed_values
            .checked_add(removed)
            .ok_or_else(DecodeError::invalid)?;
        Ok(rewritten)
    };
    let data = rewrite_length_delimited_path(source, &[4, 1, 6], options, work, &mut leaf)?;
    Ok((data, removed_values))
}

pub(super) fn rewrite_cell_record_tile_edges_inner(
    source: &[u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let mut removed_values = 0usize;
    let mut leaf = |expanded_edges: &[u8], work: &mut WorkBudget| {
        let (rewritten, removed) =
            prune_expanded_edges(expanded_edges, removed_internal_owner_ids, options, work)?;
        removed_values = removed_values
            .checked_add(removed)
            .ok_or_else(DecodeError::invalid)?;
        Ok(rewritten)
    };
    let data = rewrite_length_delimited_path(source, &[4, 6], options, work, &mut leaf)?;
    Ok((data, removed_values))
}

fn prune_expanded_edges(
    source: &[u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(Vec<u8>, usize), DecodeError> {
    let values = collect_expanded_edges(source, options, work)?;
    let mut remove = Vec::new();
    work.charge(values[4].len())?;
    remove.try_reserve_exact(values[4].len()).map_err(|_| {
        DecodeError::limited(DecodeLimit::Allocation {
            requested: values[4].len(),
        })
    })?;
    let mut removed_values = 0usize;
    for internal_owner_id in &values[4] {
        let should_remove = contains_u32(removed_internal_owner_ids, *internal_owner_id, work)?;
        remove.push(should_remove);
        removed_values = removed_values
            .checked_add(usize::from(should_remove))
            .ok_or_else(DecodeError::invalid)?;
    }
    if removed_values == 0 {
        return Ok((copy_bytes(source, work)?, 0));
    }
    let mut cursors = [0usize; 3];
    let data = rewrite_message(source, options, work, |field, _raw, work| {
        let index = match field.number {
            3 => 0,
            4 => 1,
            5 => 2,
            _ => return Ok(FieldAction::Keep),
        };
        if let Ok(value) = field.varint() {
            let position = cursors[index];
            cursors[index] = position.checked_add(1).ok_or_else(DecodeError::invalid)?;
            if remove.get(position).copied().unwrap_or(false) {
                return Ok(FieldAction::Remove);
            }
            let _ = value;
            return Ok(FieldAction::Keep);
        }
        let payload = field.bytes()?;
        let mut packed = payload;
        let mut retained = Vec::new();
        while !packed.is_empty() {
            let value = wire::take_canonical_varint(&mut packed)?;
            let position = cursors[index];
            cursors[index] = position.checked_add(1).ok_or_else(DecodeError::invalid)?;
            if !remove.get(position).copied().unwrap_or(false) {
                append_varint(&mut retained, value, work)?;
            }
        }
        if retained == payload {
            Ok(FieldAction::Keep)
        } else {
            Ok(FieldAction::LengthDelimited(retained))
        }
    })?;
    if cursors != [values[4].len(); 3] {
        return Err(DecodeError::invalid());
    }
    Ok((data, removed_values))
}

fn collect_expanded_edges(
    source: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<[Vec<u32>; 5], DecodeError> {
    let mut values: [Vec<u32>; 5] = core::array::from_fn(|_| Vec::new());
    let mut budget = begin_scan(source, options, work)?;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, &mut budget, 1)? {
        if !(1..=5).contains(&field.number) {
            continue;
        }
        let index = usize::try_from(field.number - 1).map_err(|_| DecodeError::invalid())?;
        if let Ok(value) = field.varint() {
            push_value(&mut values[index], wire::canonical_u32(value)?, work)?;
        } else {
            let mut packed = field.bytes()?;
            while !packed.is_empty() {
                push_value(
                    &mut values[index],
                    wire::canonical_u32(wire::take_canonical_varint(&mut packed)?)?,
                    work,
                )?;
            }
        }
    }
    finish_scan(work, budget, source.len())?;
    if values[0].len() != values[1].len()
        || values[2].len() != values[3].len()
        || values[2].len() != values[4].len()
    {
        return Err(DecodeError::invalid());
    }
    Ok(values)
}

fn push_value(values: &mut Vec<u32>, value: u32, work: &mut WorkBudget) -> Result<(), DecodeError> {
    work.charge(1)?;
    values.try_reserve(1).map_err(|_| {
        DecodeError::limited(DecodeLimit::Allocation {
            requested: values.len().saturating_add(1),
        })
    })?;
    values.push(value);
    Ok(())
}
