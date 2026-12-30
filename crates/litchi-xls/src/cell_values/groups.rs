//! Formula membership follows PtgExp and PtgTbl. Excel's shared formula
//! rectangles can have holes and can even overlap other shared groups.
use super::{
    CellRange, Edit, Error, FormulaCache, Reference, Result, Storage, StructuralChange, Value,
    record_group, structural::Caches,
};
use litchi_core::binary::read_u16_le_at;
use std::collections::BTreeMap;

pub(super) const SHARED: u16 = 0x04bc;
pub(super) const ARRAY: u16 = 0x0221;
pub(super) const TABLE: u16 = 0x0236;

// Record header, fixed Formula fields, and a single PtgExp or PtgTbl.
const MEMBER: usize = 4 + 22 + 5;

pub(super) fn pointer(bytes: &[u8]) -> Option<(u16, Reference)> {
    let [op, lo, hi, column, 0] = *bytes.get(26..MEMBER)? else {
        return None;
    };
    if bytes[2..4] != [27, 0] || bytes[24..26] != [5, 0] {
        return None;
    }
    let kind = match op {
        1 if bytes[18] & 8 != 0 => SHARED,
        1 => ARRAY,
        2 => TABLE,
        _ => return None,
    };
    Some((
        kind,
        Reference {
            row: u16::from_le_bytes([lo, hi]),
            column,
        },
    ))
}

pub(super) fn is_shared(bytes: &[u8]) -> bool {
    matches!(pointer(bytes), Some((SHARED, _)))
}

fn invalid() -> Error {
    Error::UnsupportedFeature(
        "the formula group has inconsistent members, repair it in Excel before editing".into(),
    )
}

fn owner(bytes: &[u8], kind: u16) -> Result<&[u8]> {
    let raw = bytes.get(MEMBER..).ok_or_else(invalid)?;
    if raw.len() < 14 || read_u16_le_at(raw, 0)? != kind {
        return Err(invalid());
    }
    raw.get(..4 + usize::from(read_u16_le_at(raw, 2)?))
        .filter(|r| r.len() >= 14)
        .ok_or_else(invalid)
}

fn range(owner: &[u8]) -> Result<CellRange> {
    let first = Reference {
        row: read_u16_le_at(owner, 4)?,
        column: owner[8],
    };
    let last = Reference {
        row: read_u16_le_at(owner, 6)?,
        column: owner[9],
    };
    CellRange::new(first, last)
}

impl Edit {
    // Decide on the entire selection before updating any templates. Shared
    // groups are indexed once per affected sheet, in row-major order.
    pub(super) fn finish_groups(&mut self, caches: &Caches) -> Result<()> {
        let mut edits = Vec::new();
        for op in &self.structural_changes {
            let StructuralChange::Cell {
                sheet,
                reference,
                before: Some((Storage::Formula, ..)),
                after,
                records,
            } = op
            else {
                continue;
            };
            if matches!(after, Some((Storage::Formula, ..))) && records.is_none() {
                continue;
            }
            let raw = record_group::source(&self.source, *sheet, *reference)?;
            let Some((kind, anchor)) = pointer(raw) else {
                continue;
            };
            if records.as_deref().and_then(pointer).is_some() {
                continue;
            }
            edits.push((*sheet, kind, anchor, *reference));
        }
        edits.sort_unstable();
        for tab in edits.chunk_by(|a, b| a.0 == b.0) {
            let sheet = tab[0].0;
            let mut groups = BTreeMap::<Reference, Vec<Reference>>::new();
            for changes in tab.chunk_by(|a, b| (a.1, a.2) == (b.1, b.2)) {
                let (_, kind, anchor, _) = changes[0];
                if kind == SHARED {
                    groups.insert(anchor, Vec::new());
                    continue;
                }
                let area = range(owner(
                    record_group::source(&self.source, sheet, anchor)?,
                    kind,
                )?)?;
                if area.start() != anchor || changes.iter().any(|c| !area.contains(c.3)) {
                    return Err(invalid());
                }
                if area.cell_count() != Some(changes.len()) {
                    let name = if kind == ARRAY { "array" } else { "data table" };
                    let label = |at: Reference| {
                        crate::utils::cell_reference(at.row.into(), at.column.into())
                    };
                    return Err(Error::UnsupportedFeature(format!(
                        "edit the entire {name} range {}:{}",
                        label(area.start()),
                        label(area.end())
                    )));
                }
            }
            if groups.is_empty() {
                continue;
            }
            let data = &self.source.inner.sheets[sheet];
            for index in &data.cell_index.by_reference {
                let entry = &data.entries[index.entry];
                if entry.cell.storage == Storage::Formula
                    && let Some((SHARED, anchor)) =
                        pointer(&self.source.inner.workbook_stream[entry.kind_offset..])
                    && let Some(group) = groups.get_mut(&anchor)
                {
                    if group.len() >= usize::from(u8::MAX) {
                        return Err(invalid());
                    }
                    group.push(index.reference);
                }
            }
            for (old, mut members) in groups {
                let original = record_group::source(&self.source, sheet, old)?;
                let template = owner(original, SHARED)?;
                let area = range(template)?;
                if members.first() != Some(&old)
                    || usize::from(template[11]) != members.len()
                    || members.iter().any(|r| !area.contains(*r))
                {
                    return Err(invalid());
                }
                // A durable patch already carries the corrected owner and
                // the exact records of any participants that changed anchor.
                let mut replay = false;
                members.retain(|&at| {
                    let Some(i) = self.structural_index.cell(sheet, at) else {
                        return true;
                    };
                    match &self.structural_changes[i] {
                        StructuralChange::Cell {
                            records: Some(raw), ..
                        } if is_shared(raw) => {
                            replay = true;
                            true
                        },
                        StructuralChange::Cell {
                            records: None,
                            after: Some((Storage::Formula, ..)),
                            ..
                        } => true,
                        _ => false,
                    }
                });
                if !replay && !members.is_empty() {
                    self.reanchor(sheet, old, template.to_vec(), &members, caches)?;
                }
            }
        }
        Ok(())
    }

    // Relative references in ShrFmla are offsets from each participating
    // cell. Moving the template leaves its tokens and any extra data intact.
    fn reanchor(
        &mut self,
        sheet: usize,
        old: Reference,
        mut template: Vec<u8>,
        members: &[Reference],
        caches: &Caches,
    ) -> Result<()> {
        let new = members[0];
        template[4..6].copy_from_slice(&new.row.to_le_bytes());
        template[6..8].copy_from_slice(&members.last().ok_or_else(invalid)?.row.to_le_bytes());
        template[8] = members.iter().map(|r| r.column).min().ok_or_else(invalid)?;
        template[9] = members.iter().map(|r| r.column).max().ok_or_else(invalid)?;
        template[11] = u8::try_from(members.len()).map_err(|_| invalid())?;
        for &at in members {
            if new == old && at != new {
                continue;
            }
            let raw = record_group::source(&self.source, sheet, at)?;
            let mut bytes = raw[..MEMBER].to_vec();
            bytes[27..29].copy_from_slice(&new.row.to_le_bytes());
            bytes[29] = new.column;
            if at == new {
                bytes.extend_from_slice(&template);
            }
            let data = &self.source.inner.sheets[sheet];
            let cell = &data.entries[data.unique_entry_index(at)?.ok_or_else(invalid)?].cell;
            let value = if caches.cleared(sheet, at) {
                bytes[10..18].copy_from_slice(&super::encode_formula_cache(&FormulaCache::Empty));
                bytes[18] |= 1;
                Value::FormulaCache(FormulaCache::Empty)
            } else {
                let string = if at == old {
                    MEMBER + template.len()
                } else {
                    MEMBER
                };
                bytes.extend_from_slice(&raw[string..]);
                cell.value.clone()
            };
            self.stage_structural(StructuralChange::Cell {
                sheet,
                reference: at,
                before: Some((Storage::Formula, cell.value.clone(), cell.style)),
                after: Some((Storage::Formula, value, cell.style)),
                records: Some(bytes),
            })?;
        }
        Ok(())
    }
}
