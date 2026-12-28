//! Whole lines use the same position and dependency checks as a rectangular
//! shift. Their semantic inverse also needs the old FormulaValue, calculation
//! bit and any String records, since it normally just removes the inserted line.

use super::*;
use crate::cell_values::{Snapshot, parse_reference, record_group};
use litchi_core::patch::PatchOperation;

#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(in crate::cell_values::structural) struct Caches {
    forward: Vec<u8>,
    inverse: Vec<u8>,
    entries: BTreeMap<(usize, Reference), Vec<u8>>,
}

pub(in crate::cell_values::structural) type Updates<'a> = BTreeMap<Reference, &'a [u8]>;

pub(in crate::cell_values) fn updates(
    changes: &[StructuralChange],
) -> BTreeMap<usize, Updates<'_>> {
    let mut updates = BTreeMap::new();
    for change in changes {
        if let StructuralChange::Rows {
            edges: Some(history),
            ..
        }
        | StructuralChange::Columns {
            edges: Some(history),
            ..
        } = change
        {
            for (&(sheet, cell), bytes) in &history.caches.entries {
                updates
                    .entry(sheet)
                    .or_insert_with(BTreeMap::new)
                    .insert(cell, bytes.as_slice());
            }
        }
    }
    updates
}

fn stale() -> Error {
    Error::PatchConflict {
        operation: "edit cells",
        reason: "shifted formula result does not match the stored inverse",
    }
}

impl Caches {
    pub(in crate::cell_values::structural) fn write(
        &self,
        forward: &mut BTreeMap<String, serde_json::Value>,
        inverse: &mut BTreeMap<String, serde_json::Value>,
    ) {
        for (target, data) in [(forward, &self.forward), (inverse, &self.inverse)] {
            if !data.is_empty() {
                target.insert("formula_results".into(), record_group::encode_patch(data));
            }
        }
    }

    pub(in crate::cell_values::structural) fn prepare(
        source: &Snapshot,
        tab: usize,
        shift: AxisShift,
        restore: Option<&PatchOperation>,
        records: &[RawRecord],
        bounds: &[BoundSheet],
    ) -> Result<Self> {
        let mut plan = Self::default();
        if let Some(field) = restore.and_then(|op| op.preconditions.get("formula_results")) {
            plan.forward = record_group::decode_patch(field)?;
        }
        if plan.forward.is_empty() && !records.iter().any(|r| r.kind == FORMULA) {
            return Ok(plan);
        }
        let (start, count, insert, _) = rules::axis(shift);
        let end = start.saturating_add(count - 1);
        let vertical = matches!(shift, AxisShift::Rows { .. });
        let area = if vertical {
            Area::new(start, 0, end, 255)
        } else {
            Area::new(0, start, u16::MAX, end)
        };
        let band = Band {
            area,
            vertical,
            insert,
        };
        let bytes = &source.inner.workbook_stream;
        let xti = extern_sheets(bytes, records)?;
        let mut results = results::Results::for_axis(bounds);
        let mut depth = 0usize;
        for (i, rec) in records.iter().enumerate() {
            match rec.kind {
                0x0809 => depth += 1,
                0x000a => depth = depth.saturating_sub(1),
                _ => {},
            }
            if depth != 1 {
                continue;
            }
            let p = &bytes[rec.start + 4..rec.end];
            results.begin(i, rec, p)?;
            let tokens = match rec.kind {
                FORMULA => {
                    let tokens = formula_tokens(p)?;
                    if let Some((row, col)) = formula_anchor(tokens) {
                        results.anchor(row, col);
                        continue;
                    }
                    tokens
                },
                LBL | ARRAY | SHARED_FORMULA => {
                    let (at, len) = match rec.kind {
                        LBL if p.len() >= 15 => {
                            (15 + usize::from(p[3]) * usize::from(1 + (p[14] & 1)), 4)
                        },
                        LBL => continue,
                        ARRAY => (14, 12),
                        _ => (10, 8),
                    };
                    let Some(tokens) = p.get(at..at + usize::from(binary::read_u16_le_at(p, len)?))
                    else {
                        continue;
                    };
                    tokens
                },
                _ => continue,
            };
            // Coordinate certification owns refusals for unsupported formulas.
            results.scan(tokens, rec.kind, &xti, band, tab);
        }
        let sheets: BTreeMap<_, _> = source
            .inner
            .sheets
            .iter()
            .enumerate()
            .map(|(sheet, data)| {
                (
                    bounds[data.workbook_index].position as usize,
                    (sheet, data.workbook_index),
                )
            })
            .collect();
        // Rebuilding a row block can reorder a producer's Formula records.
        // Serialize in address order, which a whole-line shift preserves.
        let mut affected = Vec::new();
        for i in results.affected(band) {
            let rec = &records[i];
            let p = &bytes[rec.start + 4..rec.end];
            let cell = parse_reference(p, FORMULA)?;
            let (_, &(sheet, index)) = sheets.range(..=rec.start).next_back().ok_or_else(stale)?;
            let point = Area::cell(cell.row(), cell.column().into());
            let Some(to) = (if index == tab {
                band.moved(point)?
            } else {
                Some(point)
            }) else {
                continue;
            };
            affected.push((sheet, cell, index, point, to, i));
        }
        affected.sort_unstable_by_key(|&(sheet, cell, ..)| (sheet, cell));
        let mut input = plan.forward.as_slice();
        for (sheet, cell, index, point, to, i) in affected {
            let rec = &records[i];
            let p = &bytes[rec.start + 4..rec.end];
            let key = |a: Area| {
                ((index as u64) << 24) | (u64::from(a.first_row) << 8) | u64::from(a.first_column)
            };
            // Already empty and flagged results need no undo bytes. On
            // replay only entries explicitly saved for this cell are restored.
            if p[6..14] == results::empty()
                && p[14] & 1 != 0
                && !input.starts_with(&key(point).to_le_bytes())
            {
                continue;
            }
            let value = if plan.forward.is_empty() {
                let string = results::string_records(records, i).map_or(&[][..], |r| &bytes[r]);
                plan.inverse.extend_from_slice(&key(to).to_le_bytes());
                plan.inverse
                    .extend_from_slice(&(string.len() as u32).to_le_bytes());
                plan.inverse.extend_from_slice(&p[6..14]);
                plan.inverse.push(p[14] & 1);
                plan.inverse.extend_from_slice(string);
                let mut empty = results::empty().to_vec();
                empty.push(1);
                empty
            } else {
                let (header, rest) = input.split_at_checked(12).ok_or_else(stale)?;
                if header[..8] != key(point).to_le_bytes()
                    || p[6..14] != results::empty()
                    || p[14] & 1 == 0
                {
                    return Err(stale());
                }
                let len = binary::read_u32_le_at(header, 8)? as usize;
                let (value, remaining) = rest.split_at_checked(9 + len).ok_or_else(stale)?;
                input = remaining;
                value.to_vec()
            };
            plan.entries.insert((sheet, cell), value);
        }
        if !input.is_empty() {
            return Err(stale());
        }
        Ok(plan)
    }
}

// Only cache fields and String companions may be restored from a patch.
pub(in crate::cell_values::structural) fn apply(
    rows: &mut BTreeMap<u16, RowData>,
    updates: &Updates<'_>,
) -> Result<()> {
    let mut remaining = updates.len();
    for (&row, data) in rows {
        let records = &mut data.cell_records;
        for i in (0..records.len()).rev() {
            if record_kind(&records[i])? != FORMULA {
                continue;
            }
            let cell = Reference::new(row.into(), cell_column(&records[i])?.into())?;
            let Some(value) = updates.get(&cell) else {
                continue;
            };
            remaining = remaining.checked_sub(1).ok_or_else(stale)?;
            records[i][10..18].copy_from_slice(&value[..8]);
            records[i][18] = (records[i][18] & !1) | (value[8] & 1);
            let mut at = i + 1;
            if let Some(next) = records.get(at)
                && matches!(record_kind(next)?, TABLE | ARRAY | SHARED_FORMULA)
            {
                at += 1;
            }
            if let Some(next) = records.get(at)
                && record_kind(next)? == STRING
            {
                let mut end = at + 1;
                while let Some(next) = records.get(end)
                    && record_kind(next)? == CONTINUE
                {
                    end += 1;
                }
                records.drain(at..end);
            }
            let raw = &value[9..];
            if !raw.is_empty() {
                let parts = split_group(raw)?;
                for (n, item) in parts.iter().enumerate() {
                    if record_kind(item)? != if n == 0 { STRING } else { CONTINUE } {
                        return Err(stale());
                    }
                }
                records.splice(at..at, parts);
            }
        }
    }
    if remaining != 0 {
        return Err(stale());
    }
    Ok(())
}
