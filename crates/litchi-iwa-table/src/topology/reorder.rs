//! Reorder existing axes without changing the table geometry.

use litchi_iwa_common::wire as w;
use litchi_numbers_wire::table_merges::read_table_merges;

use super::shift::Failure;
use super::storage::{AxisEdit, Reorder};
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
