//! Reorder existing axes without changing the table geometry.

use std::collections::BTreeMap;

use litchi_iwa_common::wire as w;
use litchi_numbers_wire::table_merges::read_table_merges;

use super::shift::Failure;
use super::storage::{AxisEdit, Reorder};
use super::structure::{map_wire, put_varint, reserve};
use super::{Error, Geometry, Step, Unsupported, checked, refuse, single_bytes, single_varint};

impl Step {
    /// Whether this step leaves all physical positions unchanged.
    #[must_use]
    pub fn is_identity(self) -> bool {
        matches!(self.edit, AxisEdit::Reorder(order) if order.from == order.to)
    }

    /// Resolve a move or swap of physical indices against the current table.
    ///
    /// # Errors
    ///
    /// Returns a position error if either index is outside the axis.
    pub fn reorder(
        geometry: Geometry,
        row_axis: bool,
        from: usize,
        to: usize,
        swap: bool,
    ) -> Result<Self, Error> {
        let count = if row_axis {
            geometry.rows
        } else {
            geometry.columns
        };
        Ok(Self {
            row_axis,
            edit: AxisEdit::Reorder(Reorder {
                from: checked(from, count, false)?,
                to: checked(to, count, false)?,
                swap,
            }),
            after: geometry,
            expand_footer: false,
        })
    }
}

// The merge owner stores one absolute colon tract per indexed formula.
// Change only its coordinates, keeping the pair index and unknown fields.
pub(super) fn merges(model: &[u8], rows: bool, order: Reorder) -> Result<Vec<u8>, Error> {
    let unsupported = || refuse(Unsupported::Merges);
    let Some(store) = single_bytes(model, 47)?
        .map(|owner| single_bytes(owner, 2))
        .transpose()?
        .flatten()
    else {
        return Ok(model.to_vec());
    };
    if super::repeated_bytes(store, 3)?.is_empty() {
        return Ok(model.to_vec());
    }
    read_table_merges(model, Default::default()).map_err(|_| unsupported())?;
    let field = if rows { 4 } else { 3 };
    let updated = w::transform_length_delimited_fields_at_path(
        model,
        &[47, 2, 3, 2, 1, 1, 40, field],
        |range| -> Result<_, Failure> {
            let first = single_varint(range, 1)?;
            let last = single_varint(range, 2)?;
            let lo = first.unwrap_or(0) as u32;
            let hi = last.unwrap_or(u64::from(lo)) as u32;
            let Some((start, end)) = order.interval(lo, hi) else {
                return Err(Failure::Refused(Unsupported::Merges));
            };
            if order.apply(lo) != start {
                return Err(Failure::Refused(Unsupported::Merges));
            }
            if lo == start {
                return Ok(range.to_vec());
            }
            let mut data =
                w::patch_varint_field(range, 1, first.is_some(), Some(u64::from(start)))?;
            if last.is_some() {
                data = w::patch_varint_field(&data, 2, true, Some(u64::from(end)))?;
            }
            Ok(data)
        },
    )
    .map_err(|_| unsupported())?;
    Ok(updated)
}

/// Rebuilt payloads indexed by physical strip and header-bucket number.
#[derive(Default)]
pub(super) struct Parts {
    pub(super) tiles: Vec<Option<Vec<u8>>>,
    pub(super) headers: Vec<Option<Vec<u8>>>,
}

pub(super) fn redistribute(
    working: &super::Working<'_, impl super::TableLeaf>,
    count: u32,
    step: Step,
    tiles: &[(u32, u64)],
    size: u64,
    buckets: &[&[u8]],
    patched: &BTreeMap<u64, Vec<u8>>,
) -> Result<Parts, Error> {
    let mut output = Parts::default();
    let crosses = |span: u64| match step.edit {
        AxisEdit::Reorder(order) => u64::from(order.from) / span != u64::from(order.to) / span,
        AxisEdit::Insert(at) | AxisEdit::Remove(at) => {
            u64::from(at) / span < u64::from(count.max(step.after.rows) - 1) / span
        },
    };
    if !tiles.is_empty() && crosses(size) {
        let mut inputs = Vec::new();
        reserve(&mut inputs, tiles.len())?;
        for &(key, id) in tiles {
            let (_, original) = super::message(working, id, &[super::TILE_MESSAGE_TYPE])?;
            inputs.push((
                u64::from(key),
                patched.get(&id).map_or(original, Vec::as_slice),
            ));
        }
        output.tiles = spread(&inputs, size, count, step, true)?;
    }
    if crosses(super::HEADER_BUCKET_ROWS) {
        let mut inputs = Vec::new();
        reserve(&mut inputs, buckets.len())?;
        for (key, reference) in buckets.iter().enumerate() {
            let id = super::references::reference_identifier(reference)?;
            let (_, data) = super::message(working, id, &[super::HEADER_BUCKET_MESSAGE_TYPE])?;
            inputs.push((key as u64, data));
        }
        output.headers = spread(&inputs, super::HEADER_BUCKET_ROWS, count, step, false)?;
    }
    Ok(output)
}

/// Redistribute sparse row records across existing tiles or header buckets.
/// Tile indices are local, header indices are global. No object is created.
fn spread(
    parts: &[(u64, &[u8])],
    span: u64,
    count: u32,
    step: Step,
    tiles: bool,
) -> Result<Vec<Option<Vec<u8>>>, Error> {
    let field = if tiles { 5 } else { 2 };
    let layout = || refuse(Unsupported::StorageLayout);
    let mut moved = Vec::new();
    let after = step.after.rows;
    reserve(&mut moved, after as usize)?;
    moved.resize(after as usize, None);
    let mut crossed = false;
    for &(key, data) in parts {
        let base = key.checked_mul(span).ok_or_else(layout)?;
        for record in super::repeated_bytes(data, field)? {
            let index = single_varint(record, 1)?.ok_or_else(layout)?;
            let row = if tiles {
                base.checked_add(index).ok_or_else(layout)?
            } else {
                index
            };
            if row >= u64::from(count) || row / span != key {
                return Err(layout());
            }
            let Some(dest) = step.shifted(row as u32)? else {
                if !tiles && single_varint(record, 3)?.unwrap_or(0) != 0 {
                    return Err(refuse(Unsupported::HiddenAxis));
                }
                continue;
            };
            crossed |= u64::from(dest) / span != key;
            if moved[dest as usize].replace(record).is_some() {
                return Err(Error::InvalidSource);
            }
        }
    }
    if !crossed {
        return Ok(Vec::new());
    }
    let mut output = Vec::new();
    let length = u64::from(count.max(after)).div_ceil(span) as usize;
    reserve(&mut output, length)?;
    output.resize_with(length, || None);
    for &(key, data) in parts {
        let base = key.checked_mul(span).ok_or_else(layout)?;
        let mut records = Vec::new();
        let mut extent = 0;
        for row in base..base.saturating_add(span).min(u64::from(after)) {
            if let Some(record) = moved[row as usize].take() {
                let index = if tiles { row - base } else { row };
                reserve(&mut records, 1)?;
                records.push(put_varint(record, 1, index)?);
                extent = index + 1;
            }
        }
        let mut bytes = w::rewrite_repeated_length_delimited_fields(data, field, &records)
            .map_err(|e| map_wire(&e))?;
        if tiles {
            let original = super::repeated_bytes(data, field)?.len() as u64;
            let num = single_varint(data, 4)?.ok_or_else(layout)?;
            let size = if num == original {
                records.len() as u64
            } else {
                extent
            };
            bytes = put_varint(&bytes, 4, size)?;
        }
        if output
            .get_mut(key as usize)
            .ok_or_else(layout)?
            .replace(bytes)
            .is_some()
        {
            return Err(Error::InvalidSource);
        }
    }
    if moved.iter().any(Option::is_some) {
        return Err(layout());
    }
    Ok(output)
}
