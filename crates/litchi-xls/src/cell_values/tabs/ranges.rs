//! An XTI keeps its two named endpoints, except when deleting a tab or
//! moving one endpoint past the other. In that case the neighbour left
//! inside the old span supplies the new endpoint.

use super::{EOF, EXTERN_SHEET, Error, LBL, Result, TabChangeKind, binary};
use litchi_core::patch::PatchOperation;

impl TabChangeKind {
    pub(in crate::cell_values) fn legacy_reorder(&self) -> bool {
        matches!(self, Self::Reorder { movement, .. } if movement.legacy)
    }

    /// An unchanged set of tabs (including a reversal) retains its
    /// cached totals. Check the span once per XTI, before scanning cells.
    pub(in crate::cell_values) fn changes_span(&self, slot: usize, positions: &[usize]) -> bool {
        let first = positions[0];
        let last = positions[positions.len() - 1];
        if let Self::Reorder { movement, .. } = self
            && (movement.restore.binary_search(&slot).is_ok()
                || (movement.source.is_some() && first > last))
        {
            return true;
        }
        let range = first.min(last)..=first.max(last);
        first == usize::MAX
            || last == usize::MAX
            || first.abs_diff(last) != positions.len() - 1
            || positions.iter().any(|pos| !range.contains(pos))
    }

    /// Ordinary formulas can depend on the order or membership of a
    /// multi-sheet range even without a formula-observing function.
    pub(in crate::cell_values) fn affects_inputs(&self, stream: &[u8]) -> Result<bool> {
        if matches!(self, Self::Remove { .. })
            || matches!(self, Self::Reorder { movement, .. } if !movement.restore.is_empty())
        {
            return Ok(true);
        }
        for record in litchi_biff::Records::new(stream, litchi_biff::Limits::default())? {
            let record = record?;
            match record.kind().get() {
                EOF => break,
                // SHEET observes the tab order even without a multi-sheet range.
                LBL if record.payload().get(3) == Some(&11)
                    && crate::sheet_features::edit::defined_name(record.payload())
                        .is_some_and(|name| name.eq_ignore_ascii_case("_xlfn.SHEET")) =>
                {
                    return Ok(true);
                },
                EXTERN_SHEET
                    if record.payload().get(2..).is_some_and(|p| {
                        p.chunks_exact(6).any(|entry| entry[2..4] != entry[4..])
                    }) =>
                {
                    return Ok(true);
                },
                _ => {},
            }
        }
        Ok(false)
    }
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(in crate::cell_values) struct Movement {
    source: Option<usize>,
    // Unmarked reorders were saved when all sheets in the span had
    // to stay together, even when its original endpoints moved inward.
    legacy: bool,
    restore: Vec<usize>,
    crossed: Vec<usize>,
    pub(super) deleted: Vec<usize>,
    slot: usize,
    restored: usize,
}

fn invalid() -> Error {
    Error::InvalidData("invalid sheet move in tab patch".into())
}

impl Movement {
    pub(in crate::cell_values) fn new(source: usize) -> Self {
        Self {
            source: Some(source),
            ..Self::default()
        }
    }

    pub(in crate::cell_values) fn read(op: &PatchOperation, order: &[usize]) -> Result<Self> {
        let Some(value) = op.preconditions.get("moved") else {
            if op.preconditions.contains_key("restore_spans") {
                return Err(invalid());
            }
            let legacy = match op.preconditions.get("span_ends") {
                None => true,
                Some(serde_json::Value::Bool(true)) => false,
                _ => return Err(invalid()),
            };
            return Ok(Self {
                legacy,
                ..Self::default()
            });
        };
        if op.preconditions.contains_key("span_ends") {
            return Err(invalid());
        }
        let index = |v: &serde_json::Value| {
            v.as_u64()
                .and_then(|i| usize::try_from(i).ok())
                .ok_or_else(invalid)
        };
        let source = index(value)?;
        if source >= order.len() || !order.iter().copied().filter(|i| *i != source).is_sorted() {
            return Err(invalid());
        }
        let mut movement = Self::new(source);
        if let Some(slots) = op.preconditions.get("restore_spans") {
            for v in slots.as_array().ok_or_else(invalid)? {
                movement.restore.push(index(v)?);
            }
            if !movement.restore.windows(2).all(|w| w[0] < w[1]) {
                return Err(invalid());
            }
        }
        Ok(movement)
    }

    pub(super) fn finish(&self) -> Result<()> {
        if self.restored != self.restore.len() {
            return Err(invalid());
        }
        Ok(())
    }

    pub(in crate::cell_values) fn write(
        &self,
        op: &mut PatchOperation,
        inverse: &mut PatchOperation,
        positions: &[usize],
    ) {
        if self.source.is_none() && !self.legacy {
            op.preconditions.insert("span_ends".into(), true.into());
            inverse
                .preconditions
                .insert("span_ends".into(), true.into());
        }
        if let Some(source) = self.source {
            op.preconditions.insert("moved".into(), source.into());
            inverse
                .preconditions
                .insert("moved".into(), positions[source].into());
            if !self.crossed.is_empty() {
                inverse
                    .preconditions
                    .insert("restore_spans".into(), serde_json::json!(self.crossed));
            }
            if !self.restore.is_empty() {
                op.preconditions
                    .insert("restore_spans".into(), serde_json::json!(self.restore));
            }
        }
    }
}

pub(super) fn remap_extern_sheet(
    payload: &[u8],
    internal: &[u16],
    old_to_new: &[Option<usize>],
    movement: &mut Movement,
) -> Result<Vec<u8>> {
    if payload.len() < 2 {
        return Err(Error::InvalidRecord {
            record_type: EXTERN_SHEET,
            message: "ExternSheet is truncated".into(),
        });
    }
    let count = usize::from(binary::read_u16_le_at(payload, 0)?);
    if payload.len() != 2 + count * 6 {
        return Err(Error::InvalidRecord {
            record_type: EXTERN_SHEET,
            message: "ExternSheet count does not match its payload".into(),
        });
    }
    let mut output = payload.to_vec();
    for index in 0..count {
        let slot = movement.slot;
        movement.slot += 1;
        let offset = 2 + index * 6;
        if !internal.contains(&binary::read_u16_le_at(payload, offset)?) {
            continue;
        }
        let first = binary::read_u16_le_at(payload, offset + 2)?;
        let last = binary::read_u16_le_at(payload, offset + 4)?;
        // 0xFFFE addresses the workbook and 0xFFFF a deleted reference.
        if matches!(first, 0xfffe | 0xffff) || matches!(last, 0xfffe | 0xffff) {
            continue;
        }
        let first = usize::from(first);
        let last = usize::from(last);
        if first > last || last >= old_to_new.len() {
            return Err(Error::InvalidRecord {
                record_type: EXTERN_SHEET,
                message: "internal ExternSheet range is invalid".into(),
            });
        }
        let mut surviving = old_to_new[first..=last].iter().copied().flatten();
        let Some(start) = surviving.next() else {
            movement.deleted.push(slot);
            output[offset + 2..offset + 6].fill(0xff);
            continue;
        };
        let end = surviving.next_back().unwrap_or(start);
        let (minimum, maximum) = if let Some(source) = movement.source {
            if movement.restore.get(movement.restored) == Some(&slot) {
                movement.restored += 1;
                let target = old_to_new[source].ok_or_else(invalid)?;
                if target + 1 == start && source > target {
                    (target, end)
                } else if end + 1 == target && source < target {
                    (start, target)
                } else {
                    return Err(invalid());
                }
            } else if start > end {
                movement.crossed.push(slot);
                if source == first {
                    (old_to_new[first + 1].ok_or_else(invalid)?, end)
                } else {
                    (start, old_to_new[last - 1].ok_or_else(invalid)?)
                }
            } else {
                (start, end)
            }
        } else if movement.legacy {
            let (low, high) = old_to_new[first..=last]
                .iter()
                .flatten()
                .fold((start, start), |(lo, hi), &i| (lo.min(i), hi.max(i)));
            if high - low != last - first {
                return Err(Error::refused(
                    super::RefusalKind::InvalidValue,
                    "reorder sheets",
                    "the saved order would split a 3-D range. Make a new sheet edit instead",
                ));
            }
            (low, high)
        } else {
            (start.min(end), start.max(end))
        };
        let to_u16 = |value: usize| {
            u16::try_from(value)
                .map_err(|_error| Error::InvalidData("ExternSheet tab exceeds u16".into()))
        };
        output[offset + 2..offset + 4].copy_from_slice(&to_u16(minimum)?.to_le_bytes());
        output[offset + 4..offset + 6].copy_from_slice(&to_u16(maximum)?.to_le_bytes());
    }
    Ok(output)
}
