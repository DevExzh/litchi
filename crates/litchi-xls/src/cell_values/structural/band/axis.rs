//! Whole lines use the same position and dependency checks as a rectangular
//! shift. Their semantic inverse also needs the old FormulaValue, calculation
//! bit and any String records, since it normally just removes the inserted line.

mod strings;
mod writes;
use super::*;
use crate::cell_values::result_history;
use crate::cell_values::{Snapshot, parse_reference, record_group};
pub(crate) use writes::InputChange;
pub(in crate::cell_values) use writes::{certify_cleared, formula_observer};

#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(in crate::cell_values) struct Caches {
    forward: Vec<u8>,
    inverse: Vec<u8>,
    // Ordinary writes clear results in source address order. Only replay
    // and structural edits need a map of replacement payloads.
    pending: Vec<(usize, Reference)>,
    entries: BTreeMap<(usize, Reference), Vec<u8>>,
    tables: Vec<(usize, Reference, bool)>,
    fixed: Vec<usize>,
    strings: Vec<std::ops::Range<usize>>,
}

#[derive(Default)]
pub(in crate::cell_values) struct Updates<'a> {
    pub(in crate::cell_values) cells: BTreeMap<Reference, &'a [u8]>,
    tables: Vec<(Reference, bool)>,
}

pub(in crate::cell_values) fn updates<'a>(
    changes: &'a [StructuralChange],
    writes: &'a Caches,
) -> BTreeMap<usize, Updates<'a>> {
    let mut updates = BTreeMap::<usize, Updates<'_>>::new();
    for caches in std::iter::once(writes).chain(changes.iter().filter_map(|change| {
        if let StructuralChange::Rows {
            edges: Some(history),
            ..
        }
        | StructuralChange::Columns {
            edges: Some(history),
            ..
        } = change
        {
            Some(&history.caches)
        } else {
            None
        }
    })) {
        for &(sheet, cell) in &caches.pending {
            updates
                .entry(sheet)
                .or_default()
                .cells
                .insert(cell, &crate::records::PENDING_RESULT);
        }
        for (&(sheet, cell), bytes) in &caches.entries {
            let bytes = if bytes.is_empty() {
                &crate::records::PENDING_RESULT[..]
            } else {
                bytes
            };
            updates.entry(sheet).or_default().cells.insert(cell, bytes);
        }
        for &(sheet, cell, flag) in &caches.tables {
            updates.entry(sheet).or_default().tables.push((cell, flag));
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

// The low seven bytes identify the column, row and sheet (at most
// 32 bits for a sheet index in a BIFF stream). For results without
// String records use the high byte for a marker, the calculation bit
// and the number of low zero bytes omitted from the little-endian value.
// A zero high byte keeps the original layout, including old patches.
fn save(out: &mut Vec<u8>, key: u64, value: &[u8], string: &[u8]) {
    let mut header = key.to_le_bytes();
    let flag = value[8] & 1;
    if string.is_empty() {
        let zeros = value[..8].iter().take_while(|&&n| n == 0).count();
        header[7] = 0x80 | (zeros as u8) << 1 | flag;
        out.extend_from_slice(&header);
        out.extend_from_slice(&value[zeros..8]);
    } else {
        out.extend_from_slice(&header);
        out.extend_from_slice(&(string.len() as u32).to_le_bytes());
        out.extend_from_slice(&value[..8]);
        out.push(flag);
        out.extend_from_slice(string);
    }
}

fn restore_value(input: &mut &[u8]) -> Result<Vec<u8>> {
    let (header, rest) = input.split_at_checked(8).ok_or_else(stale)?;
    let tag = header[7];
    if tag == 0 {
        let len = binary::read_u32_le_at(rest, 0)? as usize;
        let (value, remaining) = rest[4..]
            .split_at_checked(9usize.saturating_add(len))
            .ok_or_else(stale)?;
        *input = remaining;
        return Ok(value.to_vec());
    }
    if !(0x80..=0x91).contains(&tag) {
        return Err(stale());
    }
    let zeros = usize::from((tag & 0x7f) >> 1);
    let (bytes, remaining) = rest.split_at_checked(8 - zeros).ok_or_else(stale)?;
    *input = remaining;
    let mut value = vec![0; 9];
    value[zeros..8].copy_from_slice(bytes);
    value[8] = tag & 1;
    Ok(value)
}

// Observe the original tokens during coordinate certification, before
// 3-D references are rewritten. Only group templates need a separate scan.
pub(in crate::cell_values::structural) struct Scan {
    results: results::Results,
    band: Band,
    depth: usize,
    shifts: BTreeMap<usize, Band>,
}

impl Scan {
    pub(in crate::cell_values::structural) fn new(
        bounds: &[BoundSheet],
        tab: usize,
        shift: AxisShift,
    ) -> Self {
        Self {
            results: results::Results::for_axis(bounds, tab),
            band: Self::axis(shift),
            depth: 0,
            shifts: BTreeMap::new(),
        }
    }

    pub(in crate::cell_values::structural) fn axis(shift: AxisShift) -> Band {
        let (start, count, insert, _) = rules::axis(shift);
        let end = start.saturating_add(count - 1);
        let vertical = matches!(shift, AxisShift::Rows { .. });
        let area = if vertical {
            Area::new(start, 0, end, 255)
        } else {
            Area::new(0, start, u16::MAX, end)
        };
        Band {
            line: Some(shift),
            area,
            vertical,
            insert,
        }
    }

    pub(in crate::cell_values::structural) fn begin(
        &mut self,
        i: usize,
        rec: &RawRecord,
        p: &[u8],
        xti: &ExternSheets,
    ) -> Result<()> {
        match rec.kind {
            0x0809 => self.depth += 1,
            0x000a => self.depth = self.depth.saturating_sub(1),
            _ => {},
        }
        if self.depth == 1 {
            self.results.track_text = !xti.observers.is_empty();
            self.results.begin(i, rec, p, self.band)?;
            if matches!(rec.kind, ARRAY | SHARED_FORMULA) {
                let at = if rec.kind == ARRAY { 14 } else { 10 };
                let len = usize::from(binary::read_u16_le_at(p, at - 2)?);
                if p.get(at..at + len)
                    .and_then(|tokens| self.results.scan(tokens, xti, self.band))
                    .is_none()
                {
                    self.results.unknown();
                }
            }
        }
        Ok(())
    }

    pub(in crate::cell_values::structural) fn anchor(&mut self, row: u16, col: u16) {
        if self.depth == 1 {
            self.results.anchor(row, col);
        }
    }

    pub(in crate::cell_values::structural) fn references(
        &mut self,
        tokens: &[u8],
        xti: &ExternSheets,
    ) -> Option<crate::formula::FormulaReferences> {
        if self.depth != 1 {
            return crate::formula::formula_reference_spans(tokens);
        }
        let formula = self.results.scan(tokens, xti, self.band)?;
        Some(crate::formula::FormulaReferences {
            same_sheet: formula.same,
            three_d: formula.three,
            indirect: formula.indirect,
        })
    }
}

impl Caches {
    pub(in crate::cell_values::structural) fn write(
        &self,
        forward: &mut BTreeMap<String, serde_json::Value>,
        inverse: &mut BTreeMap<String, serde_json::Value>,
        blobs: &mut result_history::Bundles,
    ) -> Result<()> {
        result_history::write(forward, &self.forward, &mut blobs.forward)?;
        result_history::write(inverse, &self.inverse, &mut blobs.inverse)
    }

    pub(in crate::cell_values::structural) fn prepare(
        source: &Snapshot,
        scan: Scan,
        sheet: Option<usize>,
        restore: Option<result_history::Restore<'_>>,
        records: &[RawRecord],
        bounds: &[BoundSheet],
    ) -> Result<Self> {
        let mut plan = Self::default();
        if let Some((op, blobs)) = restore
            && let Some(field) = op.preconditions.get("formula_results")
        {
            plan.forward = result_history::read(field, blobs)?;
        }
        let Scan {
            mut results,
            band,
            shifts,
            ..
        } = scan;
        let tab = sheet.map(|sheet| {
            let target = &source.inner.sheets[sheet];
            results.cells_moved = if band.vertical {
                target.any_rows(band.area.first_row, u16::MAX)
            } else {
                target.any_columns(band.area.first_column as u8, u8::MAX)
            };
            target.workbook_index
        });
        // Older writers also invalidated coordinate-only readers such as
        // ROWS. Include their saved cells even if today's graph skips them.
        if !plan.forward.is_empty() {
            let mut saved = plan.forward.as_slice();
            while !saved.is_empty() {
                let header = saved.first_chunk::<8>().ok_or_else(stale)?;
                if header[7] == 0x92 {
                    saved = &saved[8..];
                    continue;
                }
                let tab = u32::from_le_bytes([header[3], header[4], header[5], header[6]]);
                let sheet = bounds.get(tab as usize).ok_or_else(stale)?;
                let row = u16::from_le_bytes([header[1], header[2]]);
                results.restore(sheet.position as usize, row, header[0]);
                restore_value(&mut saved)?;
            }
        }
        let order = std::mem::take(&mut results.tab_order);
        let invalid = results.affected(band);
        if plan.forward.is_empty() && invalid.is_empty() {
            return Ok(plan);
        }
        // A translated range may now look pinned. Its edge history
        // restores both endpoints, so it has no result to restore.
        let restoring_edges = restore.is_some_and(|(op, _)| {
            op.preconditions.contains_key("sheet_edges")
                || op.preconditions.contains_key("workbook_edges")
        });
        let bytes = &source.inner.workbook_stream;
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
        for i in invalid {
            let rec = &records[i];
            let p = &bytes[rec.start + 4..rec.end];
            let cell = if rec.kind == TABLE {
                Reference::new(binary::read_u16_le_at(p, 0)?.into(), p[4].into())?
            } else {
                parse_reference(p, FORMULA)?
            };
            let (_, &(sheet, index)) = sheets.range(..=rec.start).next_back().ok_or_else(stale)?;
            let destination = order.get(index).copied().unwrap_or(index);
            if destination == usize::MAX {
                continue;
            }
            let point = Area::cell(cell.row(), cell.column().into());
            let Some(to) = (if Some(index) == tab {
                band.moved(point)?
            } else if let Some(shift) = shifts.get(&sheet) {
                shift.moved(point)?
            } else {
                Some(point)
            }) else {
                continue;
            };
            // A preceding edit in a batch may already have invalidated
            // this result. No cache needs saving or ordering in that case.
            let empty = if rec.kind == TABLE {
                p[6] & 1 != 0
            } else {
                crate::records::formula_is_pending(p)
            };
            if !plan.forward.is_empty() || !empty {
                let slot = if plan.forward.is_empty() {
                    destination
                } else {
                    index
                };
                affected.push((sheet, cell, slot, point, to, i, empty));
            }
        }
        affected.sort_unstable_by_key(|&(_, cell, slot, _, _, i, _)| (slot, cell, i));
        let mut input = plan.forward.as_slice();
        for (sheet, cell, index, point, to, i, empty) in affected {
            let rec = &records[i];
            let p = &bytes[rec.start + 4..rec.end];
            let key = |a: Area| {
                ((index as u64) << 24) | (u64::from(a.first_row) << 8) | u64::from(a.first_column)
            };
            // Tag the TABLE separately from the Formula at the same address.
            // Earlier inverses without this tag leave the owner untouched.
            const TABLE_FLAG: u64 = 0x92 << 56;
            if rec.kind == TABLE {
                if !empty {
                    plan.inverse
                        .extend_from_slice(&(key(to) | TABLE_FLAG).to_le_bytes());
                    plan.tables.push((sheet, cell, true));
                    if tab.is_none() {
                        plan.fixed.push(rec.start);
                    }
                } else if input.starts_with(&(key(point) | TABLE_FLAG).to_le_bytes()) && empty {
                    input = &input[8..];
                    plan.tables.push((sheet, cell, false));
                }
                continue;
            }
            let saved =
                input.starts_with(&key(point).to_le_bytes()[..7]) && input.get(7) != Some(&0x92);
            if !saved && (empty || restoring_edges) {
                continue;
            }
            // Older inverses may have saved only a subset of the results
            // we now follow. Clear the others just as for a forward edit.
            let value = if !saved {
                let string = results::string_records(records, i).map_or(&[][..], |r| &bytes[r]);
                save(&mut plan.inverse, key(to), &p[6..15], string);
                if tab.is_none() {
                    plan.fixed.push(rec.start);
                    if let Some(range) = results::string_records(records, i) {
                        plan.strings.push(range);
                    }
                }
                Vec::new()
            } else {
                let restored = restore_value(&mut input)?;
                // Only an explicit saved inverse identifies the old,
                // untagged placeholder at this address.
                let legacy = p[6..14] == [3, 0, 0, 0, 0, 0, 0xff, 0xff] && p[14] & 1 != 0;
                if !empty && !legacy {
                    let string = results::string_records(records, i).map_or(&[][..], |r| &bytes[r]);
                    if restored[..8] == p[6..14]
                        && restored[8] == p[14] & 1
                        && restored[9..] == *string
                    {
                        continue;
                    }
                    return Err(stale());
                }
                restored
            };
            if tab.is_none() && order.is_empty() && plan.forward.is_empty() {
                // Without a tab reorder, the sort key is the workbook index.
                // Worksheets follow that order even with chart tabs between
                // them. Count each address once for in-place eligibility.
                if plan.pending.last() != Some(&(sheet, cell)) {
                    plan.pending.push((sheet, cell));
                }
            } else {
                plan.entries.insert((sheet, cell), value);
            }
        }
        if !input.is_empty() {
            return Err(stale());
        }
        debug_assert!(plan.pending.is_sorted());
        plan.strings.sort_unstable_by_key(|r| r.start);
        Ok(plan)
    }
}

#[cfg(test)]
thread_local! {
    static ROW_PASSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

// Only calculation flags, cache fields and String companions may be restored from a patch.
pub(in crate::cell_values::structural) fn apply(
    rows: &mut BTreeMap<u16, RowData>,
    updates: &Updates<'_>,
) -> Result<()> {
    #[cfg(test)]
    ROW_PASSES.set(ROW_PASSES.get() + 1);
    for &(cell, flag) in &updates.tables {
        let data = rows.get_mut(&cell.row()).ok_or_else(stale)?;
        let record = data
            .cell_records
            .iter_mut()
            .find(|r| record_kind(r).ok() == Some(TABLE) && r.get(8) == Some(&cell.column()))
            .ok_or_else(stale)?;
        record[10] = (record[10] & !1) | u8::from(flag);
    }
    let mut remaining = updates.cells.len();
    for (&row, data) in rows {
        let records = &mut data.cell_records;
        for i in (0..records.len()).rev() {
            if record_kind(&records[i])? != FORMULA {
                continue;
            }
            let cell = Reference::new(row.into(), cell_column(&records[i])?.into())?;
            let Some(value) = updates.cells.get(&cell) else {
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

#[test]
fn compact_and_legacy_results_replay_together() {
    let old = [0; 21];
    let mut bytes = old.to_vec();
    for (n, bits) in [0, 4f64.to_bits(), u64::MAX].into_iter().enumerate() {
        let mut value = bits.to_le_bytes().to_vec();
        value.push(1);
        save(&mut bytes, n as u64, &value, &[]);
    }
    assert!(bytes.len() < 21 + 3 * 16);
    let mut input = bytes.as_slice();
    assert_eq!(restore_value(&mut input).unwrap(), [0; 9]);
    for bits in [0, 4f64.to_bits(), u64::MAX] {
        let restored = restore_value(&mut input).unwrap();
        assert_eq!(restored[..8], bits.to_le_bytes());
        assert_eq!(restored[8], 1);
    }
    assert!(input.is_empty());
}

#[test]
fn numeric_writes_use_the_original_formula_offsets_without_rebuilding_rows() {
    let book = crate::Package::from_bytes(include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-formula-owners.xls"
    )))
    .unwrap();
    ROW_PASSES.set(0);
    let mut edit = book.edit().unwrap();
    edit.set_value("Sheet1", Reference::new(4, 11).unwrap(), Value::Number(25.))
        .unwrap();
    let changed = edit.commit().unwrap();
    let reader = changed.package().reader_ref().unwrap();
    assert!(reader.xls_worksheet(0).unwrap().data_tables()[1].always_calc());
    assert_eq!(ROW_PASSES.get(), 0);
}

#[test]
fn clearing_a_text_result_carries_the_cell_index_and_relocates_later_fields() {
    use std::sync::Arc;
    let mut builder = crate::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    let after = builder.add_worksheet("After").unwrap();
    builder.write_number(data, 0, 0, 1.).unwrap();
    builder.write_formula(data, 0, 1, "A1&1").unwrap();
    builder.write_number(data, 1, 0, 7.).unwrap();
    builder.write_number(after, 0, 0, 3.).unwrap();
    let mut edit = builder.build().unwrap().edit().unwrap();
    edit.set_value(
        0,
        Reference::new(0, 1).unwrap(),
        Value::FormulaCache(crate::cell_values::FormulaCache::String("11".into())),
    )
    .unwrap();
    let source = edit.commit().unwrap().into_package().cell_values().unwrap();
    let mut edit = source.edit();
    edit.set_number("Data".into(), Reference::new(0, 0).unwrap(), 2.)
        .unwrap();
    let plan = Caches::for_writes(&edit, None).unwrap();
    let result = Reference::new(0, 1).unwrap();
    assert_eq!(plan.pending, [(0, result)]);
    assert!(plan.entries.is_empty());
    assert!(plan.cleared(0, result));
    assert_eq!(
        updates(&[], &plan)[&0].cells[&result],
        crate::records::PENDING_RESULT
    );
    ROW_PASSES.set(0);
    let changed = edit.commit().unwrap();
    let current = changed.package();
    assert_eq!(ROW_PASSES.get(), 0);
    for (a, b) in source.inner.sheets.iter().zip(&current.inner.sheets) {
        assert!(Arc::ptr_eq(&a.cell_index, &b.cell_index));
    }
    let mut edit = current.edit();
    for (sheet, row) in [("Data", 1), ("After", 0)] {
        edit.set_number(sheet.into(), Reference::new(row, 0).unwrap(), 9.)
            .unwrap();
    }
    let next = edit.commit().unwrap();
    let reopened = crate::Package::from_bytes(next.package().bytes())
        .unwrap()
        .cell_values()
        .unwrap();
    for (sheet, row) in [("Data", 1), ("After", 0)] {
        let s = reopened.worksheet(sheet.into()).unwrap().unwrap();
        assert_eq!(
            s.cell(Reference::new(row, 0).unwrap())
                .unwrap()
                .unwrap()
                .value(),
            &Value::Number(9.)
        );
    }
}
