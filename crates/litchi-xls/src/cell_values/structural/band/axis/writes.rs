//! Reuse the shift dependency graph and cache history for writes. A plain
//! value edit has no moving band and every changed coordinate is a seed.
use super::*;
use crate::cell_values::{
    Edit, ResourceChange, change_is_effective, tabs::TabChangeKind, values_equal,
};
use litchi_core::patch::ReversibleOperation;

pub(in crate::cell_values) fn formula_observer(p: &[u8]) -> Option<bool> {
    // GET.CELL is a macro function in a defined name. Look for its
    // PtgFuncVar before decoding formulas, then check its selector in scan.
    if p.get(15..).is_some_and(|body| {
        body.windows(4)
            .any(|w| matches!(w, [0x22 | 0x42 | 0x62, 2, 185, 0]))
    }) {
        return Some(false);
    }
    if !matches!(p.get(3), Some(15 | 17)) {
        return None;
    }
    let name = crate::sheet_features::edit::defined_name(p)?;
    if name.eq_ignore_ascii_case("_xlfn.FORMULATEXT") {
        Some(false)
    } else if name.eq_ignore_ascii_case("_xlfn.ISFORMULA") {
        Some(true)
    } else {
        None
    }
}

impl Caches {
    pub(in crate::cell_values) fn cleared(&self, sheet: usize, at: Reference) -> bool {
        self.entries.contains_key(&(sheet, at))
    }

    pub(in crate::cell_values) fn is_empty(&self) -> bool {
        self.entries.is_empty() && self.tables.is_empty()
    }

    // Fixed-width writes retain the exact source offsets from the dependency
    // scan. Restoring results and removing a String still need the row editor.
    pub(in crate::cell_values) fn clear_in_place(&self, bytes: &mut [u8]) -> bool {
        if self.fixed.len() != self.entries.len() + self.tables.len() {
            return false;
        }
        for &start in &self.fixed {
            results::clear_at(bytes, start);
        }
        true
    }

    // The saved results belong to the same atomic change as their inputs.
    pub(in crate::cell_values) fn attach(&self, pair: &mut ReversibleOperation) {
        if !self.is_empty() {
            let mut forward = pair.forward().clone();
            let mut inverse = pair.inverse().clone();
            self.write(&mut forward.preconditions, &mut inverse.preconditions);
            *pair = ReversibleOperation::new(forward, inverse);
        }
    }

    pub(in crate::cell_values) fn for_writes(
        edit: &Edit,
        tabs: Option<&TabChangeKind>,
    ) -> Result<Self> {
        let source = &edit.source;
        if !source.inner.observes_formulas
            && edit.restore_results.is_none()
            && !edit.structural_changes.iter().any(|change| {
                matches!(change, StructuralChange::Cell {
                    before: Some((Storage::Formula, ..)), after, records, ..
                } if records.is_some() || !matches!(after, Some((Storage::Formula, ..))))
            })
        {
            let Some(kind) = tabs else {
                return Ok(Self::default());
            };
            if !kind.affects_inputs(&source.inner.workbook_stream)?
                || !source.inner.sheets.iter().any(|sheet| {
                    sheet
                        .entries
                        .iter()
                        .any(|entry| entry.cell.storage == Storage::Formula)
                })
            {
                return Ok(Self::default());
            }
        }
        let mut seeds = Vec::new();
        let mut renamed = Vec::new();
        let mut shifts = BTreeMap::new();
        for change in &edit.changes {
            if !matches!(change.value, Value::FormulaCache(_))
                && change_is_effective(source, change)
            {
                seeds.push((change.sheet, change.reference, false, false));
            }
        }
        for change in &edit.structural_changes {
            match change {
                StructuralChange::Cell {
                    sheet,
                    reference,
                    before,
                    after,
                    records,
                } => {
                    if let (Some(a), Some(b)) = (before, after)
                        && records.is_none()
                        && (a.0 == Storage::Formula && b.0 == Storage::Formula
                            || values_equal(&a.1, &b.1))
                    {
                        continue;
                    }
                    // Moving the shared template during patch replay leaves
                    // every surviving formula and its dependents unchanged.
                    if records
                        .as_deref()
                        .is_some_and(crate::cell_values::groups::is_shared)
                        && matches!(before, Some((Storage::Formula, ..)))
                        && crate::cell_values::groups::is_shared(record_group::source(
                            source, *sheet, *reference,
                        )?)
                    {
                        continue;
                    }
                    let old = matches!(before, Some((Storage::Formula, ..)));
                    let new = matches!(after, Some((Storage::Formula, ..)));
                    seeds.push((*sheet, *reference, old || new, old != new));
                },
                StructuralChange::RenameSheet { sheet, .. } => {
                    renamed.push(source.inner.sheets[*sheet].workbook_index)
                },
                _ => {
                    if let Some(shift) = axis_shift(change) {
                        shifts.insert(operation_sheet(change), Scan::axis(shift));
                    }
                },
            }
        }
        for resource in &edit.resource_changes {
            if let ResourceChange::FormulaCell {
                sheet, reference, ..
            } = resource
            {
                seeds.push((*sheet, *reference, true, true));
            }
        }
        if let Some(TabChangeKind::Rename { position, .. }) = tabs {
            renamed.push(*position);
        }
        if seeds.is_empty() && renamed.is_empty() && tabs.is_none() {
            return Ok(Self::default());
        }
        let bytes = &source.inner.workbook_stream;
        let records = raw_records(bytes)?;
        let bounds = bound_sheets_in(bytes, &records)?;
        let xti = extern_sheets(bytes, &records)?;
        let mut scan = Scan {
            results: results::Results::for_writes(&bounds, renamed),
            band: Band {
                area: Area::cell(0, 256),
                vertical: true,
                insert: true,
            },
            depth: 0,
            shifts,
        };
        // The inverse runs in destination tab order. Keep its saved values
        // keyed by destination index even when the substreams are reordered.
        if let Some(kind) = tabs {
            let mut order: Vec<_> = (0..bounds.len()).collect();
            match kind {
                TabChangeKind::Reorder { order: moved, .. } => {
                    for (to, &from) in moved.iter().enumerate() {
                        order[from] = to;
                    }
                },
                TabChangeKind::Rename { .. } => {},
                TabChangeKind::Insert { position, .. } => {
                    for slot in &mut order[*position..] {
                        *slot += 1;
                    }
                },
                TabChangeKind::Remove { position, .. } => {
                    for slot in &mut order[*position + 1..] {
                        *slot -= 1;
                    }
                    order[*position] = usize::MAX;
                },
            }
            if !kind.legacy_reorder() {
                for (i, &(book, first, last)) in xti.entries.iter().enumerate() {
                    let changed = Some(book) == xti.self_book
                        && first >= 0
                        && last >= first
                        && order
                            .get(first as usize..=last as usize)
                            .is_some_and(|slots| kind.changes_span(i, slots));
                    scan.results.changed_spans.push(changed);
                }
            }
            scan.results.tab_order = order;
            scan.results.count_changed = matches!(
                kind,
                TabChangeKind::Insert { .. } | TabChangeKind::Remove { .. }
            );
        }
        for (sheet, cell, formula, presence) in seeds {
            let tab = source.inner.sheets[sheet].workbook_index;
            scan.results.write(tab, cell, formula, presence);
        }
        for (i, rec) in records.iter().enumerate() {
            let p = &bytes[rec.start + 4..rec.end];
            scan.begin(i, rec, p, &xti)?;
            if scan.depth != 1 {
                continue;
            }
            let tokens = match rec.kind {
                // A write leaves any RgbExtra data in place. Only the token
                // array contributes direct references to the graph.
                FORMULA => crate::formula_metadata::formula_payload_parts(p)?.0,
                LBL if p.len() >= 15 => {
                    let at = 15 + usize::from(p[3]) * usize::from(1 + (p[14] & 1));
                    let len = usize::from(binary::read_u16_le_at(p, 4)?);
                    p.get(at..at + len).unwrap_or_default()
                },
                _ => continue,
            };
            if let Some((row, col)) = formula_anchor(tokens) {
                scan.anchor(row, col);
            } else if !tokens.is_empty() && scan.results.scan(tokens, &xti, scan.band).is_none() {
                scan.results.unknown();
            }
        }
        Self::prepare(
            source,
            scan,
            None,
            edit.restore_results.as_deref(),
            &records,
            &bounds,
        )
    }
}
