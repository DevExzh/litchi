//! Reuse the shift dependency graph and cache history for writes. A plain
//! value edit has no moving band and every changed coordinate is a seed.
mod independent;

use super::*;
use crate::cell_values::{
    Edit, ResourceChange, change_is_effective, tabs::TabChangeKind, values_equal,
};
use litchi_cfb::{SameLengthStreamSplice, StreamSpliceLimits};
use litchi_core::patch::ReversibleOperation;
use std::sync::Arc;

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

pub(in crate::cell_values) fn certify_cleared(
    source: &[u8],
    target: &[u8],
    start: usize,
    cursor: usize,
) -> Result<usize> {
    if start < cursor || target[cursor..start] != source[cursor..start] {
        return Err(Error::Internal(
            "unexpected bytes preceding cleared formula",
        ));
    }
    let mut field = [0; 19];
    field.copy_from_slice(&source[start..start + 19]);
    results::clear_at(&mut field, 0);
    if target[start..start + 19] != field {
        return Err(Error::Internal("cleared formula failed readback"));
    }
    Ok(start + 19)
}

impl Caches {
    pub(in crate::cell_values) fn cleared(&self, sheet: usize, at: Reference) -> bool {
        self.pending.binary_search(&(sheet, at)).is_ok() || self.entries.contains_key(&(sheet, at))
    }

    pub(in crate::cell_values) fn is_empty(&self) -> bool {
        self.pending.is_empty() && self.entries.is_empty() && self.tables.is_empty()
    }

    pub(in crate::cell_values) fn fits_in_place(&self) -> bool {
        self.fixed.len() == self.pending.len() + self.entries.len() + self.tables.len()
    }

    pub(in crate::cell_values) fn offsets(&self) -> Vec<usize> {
        self.fixed.clone()
    }

    pub(in crate::cell_values) fn into_fixed(self) -> Vec<usize> {
        self.fixed
    }

    // Fixed-width writes retain the exact source offsets from the dependency
    // scan. Restoring results and removing a String still need the row editor.
    pub(in crate::cell_values) fn clear_in_place(&self, bytes: &mut [u8]) -> bool {
        if !self.fits_in_place() {
            return false;
        }
        for &start in &self.fixed {
            results::clear_at(bytes, start);
        }
        true
    }

    pub(in crate::cell_values) fn clear_overlay(
        &self,
        source: &Snapshot,
        splices: &mut Vec<SameLengthStreamSplice>,
    ) -> Result<StreamSpliceLimits> {
        let limits = StreamSpliceLimits::default();
        let stream = &source.inner.workbook_stream;
        let path = &source.inner.workbook_path;
        if !self.has_strings()
            && self.fits_in_place()
            && self.fixed.len() + splices.len() <= limits.max_splices()
        {
            for &start in &self.fixed {
                // Through the low option byte of Formula or TABLE.
                let before = &stream[start..start + 19];
                let mut after = before.to_vec();
                results::clear_at(&mut after, 0);
                splices.push(SameLengthStreamSplice::new(
                    path.clone(),
                    (start + 10) as u64,
                    Arc::from(&before[10..]),
                    Arc::from(&after[10..]),
                ));
            }
            return Ok(limits);
        }
        // Removing String records relocates later fields. Apply the input
        // splices at their original offsets and keep the CFB stream length
        // with zero padding after the last worksheet EOF.
        let mut bytes = stream.to_vec();
        for splice in splices.drain(..) {
            let offset = splice.offset() as usize;
            let value = splice.replacement();
            bytes[offset..offset + value.len()].copy_from_slice(value);
        }
        if self.has_strings() || !self.clear_in_place(&mut bytes) {
            bytes = crate::cell_values::structural::apply(
                bytes,
                source,
                &mut [],
                &[],
                &[],
                &[],
                &[],
                self,
            )?;
            if bytes.len() > stream.len() {
                return Err(Error::refused(
                    RefusalKind::UnsupportedOperation,
                    "edit cells",
                    "clearing formula results grows the Workbook stream, use a package edit",
                ));
            }
            bytes.resize(stream.len(), 0);
        }
        splices.push(SameLengthStreamSplice::new(
            path.clone(),
            0,
            Arc::clone(stream),
            bytes.into(),
        ));
        // The admitted stream bounds this one replacement, including
        // workbooks larger than the default aggregate splice budget.
        StreamSpliceLimits::new(
            1,
            1,
            stream.len() as u64,
            limits.max_physical_spans().max(stream.len().div_ceil(512)),
            limits.max_path_bytes(),
        )
        .map_err(crate::cell_values::source_backed_overlay_error)
    }

    // The saved results belong to the same atomic change as their inputs.
    pub(in crate::cell_values) fn attach(
        &self,
        pair: &mut ReversibleOperation,
        blobs: &mut result_history::Bundles,
    ) -> Result<()> {
        if !self.is_empty() {
            let mut forward = pair.forward().clone();
            let mut inverse = pair.inverse().clone();
            self.write(
                &mut forward.preconditions,
                &mut inverse.preconditions,
                blobs,
            )?;
            *pair = ReversibleOperation::new(forward, inverse);
        }
        Ok(())
    }

    pub(in crate::cell_values) fn for_writes(
        edit: &Edit,
        tabs: Option<&TabChangeKind>,
    ) -> Result<Self> {
        let source = &edit.source;
        if !source.inner.has_results && edit.restore_results.is_none() {
            return Ok(Self::default());
        }
        if let Some(kind @ TabChangeKind::Reorder { .. }) = tabs
            && edit.restore_results.is_none()
            && !kind.affects_inputs(&source.inner.workbook_stream)?
        {
            return Ok(Self::default());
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
                    if matches!(before, None | Some((_, Value::Blank, _)))
                        && matches!(after, None | Some((_, Value::Blank, _)))
                    {
                        continue;
                    }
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
        let mut visibility = Vec::new();
        for change in &edit.layout_changes {
            if let crate::cell_values::layout::LayoutChange::Row {
                sheet,
                row,
                before,
                after,
            } = change
                && before.hidden != after.hidden
            {
                visibility.push((source.inner.sheets[*sheet].workbook_index, *row));
            }
        }
        if seeds.is_empty() && renamed.is_empty() && tabs.is_none() && visibility.is_empty() {
            return Ok(Self::default());
        }
        let bytes = &source.inner.workbook_stream;
        if let [(sheet, cell, false, false)] = seeds.as_slice()
            && tabs.is_none()
            && renamed.is_empty()
            && visibility.is_empty()
            && shifts.is_empty()
            && edit.restore_results.is_none()
            && independent::single(bytes, source.inner.sheets[*sheet].workbook_index, *cell)
                .is_some()
        {
            return Ok(Self::default());
        }
        let records = raw_records(bytes)?;
        let bounds = bound_sheets_in(bytes, &records)?;
        let xti = extern_sheets(bytes, &records)?;
        let mut scan = Scan::for_writes(&bounds, renamed);
        scan.shifts = shifts;
        for (tab, _) in &mut visibility {
            *tab = bounds[*tab].position as usize;
        }
        visibility.sort_unstable();
        scan.results.visibility = visibility;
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
        scan.collect_writes(bytes, &records, &xti)?;
        Self::prepare(
            source,
            scan,
            None,
            edit.restore_results
                .as_deref()
                .map(|(op, blobs)| (op, blobs)),
            &records,
            &bounds,
        )
    }
}

impl Scan {
    fn for_writes(bounds: &[BoundSheet], renamed: Vec<usize>) -> Self {
        Self {
            results: results::Results::for_writes(bounds, renamed),
            band: Band {
                line: None,
                area: Area::cell(0, 256),
                vertical: true,
                insert: true,
            },
            depth: 0,
            shifts: BTreeMap::new(),
        }
    }

    fn collect_writes(
        &mut self,
        bytes: &[u8],
        records: &[RawRecord],
        xti: &ExternSheets,
    ) -> Result<()> {
        #[cfg(test)]
        FULL_SCANS.set(FULL_SCANS.get() + 1);
        for (i, rec) in records.iter().enumerate() {
            let p = &bytes[rec.start + 4..rec.end];
            self.begin(i, rec, p, xti)?;
            if self.depth != 1 {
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
                self.anchor(row, col);
            } else if !tokens.is_empty() && self.results.scan(tokens, xti, self.band).is_none() {
                self.results.unknown();
            }
        }
        Ok(())
    }
}

pub(crate) enum InputChange<'a> {
    DateSystem,
    Text(&'a [(usize, Reference)]),
    Name {
        definition: Option<u32>,
        renamed: Option<u32>,
    },
}

impl InputChange<'_> {
    // Feature edits carry exact stream images in their patch. Only a String
    // companion changes a sheet's length and needs the row-block editor.
    pub(crate) fn invalidate(self, bytes: &mut Vec<u8>) -> Result<()> {
        let records = raw_records(bytes)?;
        if !records.iter().any(|r| r.kind == FORMULA) {
            return Ok(());
        }
        let bounds = bound_sheets_in(bytes, &records)?;
        let xti = extern_sheets(bytes, &records)?;
        let mut scan = Scan::for_writes(&bounds, Vec::new());
        match self {
            Self::DateSystem => scan.results.date_changed = true,
            Self::Name {
                definition,
                renamed,
            } => scan.results.change_name(definition, renamed),
            Self::Text(cells) => {
                for &(tab, reference) in cells {
                    scan.results.write(tab, reference, false, false);
                }
            },
        }
        scan.collect_writes(bytes, &records, &xti)?;
        let strings = scan.results.invalidate(scan.band, bytes, &records);
        if !strings.is_empty() {
            rebuild_sheets(bytes, &bounds, &strings, 0, None, scan.band)?;
        }
        Ok(())
    }
}

#[cfg(test)]
thread_local! {
    static FULL_SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cell_values::Selector;

    fn workbook() -> crate::Package {
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/poi/test-data/spreadsheet/15228.xls"
        );
        crate::Package::from_bytes(&std::fs::read(path).unwrap()).unwrap()
    }

    #[test]
    fn unrelated_value_skips_result_graph() {
        let book = workbook();
        let mut edit = book.edit().unwrap();
        edit.set_value(0, Reference::new(2, 0).unwrap(), Value::Number(5.))
            .unwrap();
        FULL_SCANS.set(0);
        edit.commit().unwrap();
        assert_eq!(FULL_SCANS.get(), 0);
    }

    #[test]
    fn a_named_input_reaches_the_saved_empty_text_of_a_volatile_formula() {
        let book = workbook();
        let pending = |book: &crate::Package| {
            let reader =
                crate::raw::Reader::new(std::io::Cursor::new(book.to_bytes().unwrap())).unwrap();
            reader
                .xls_worksheet(8)
                .unwrap()
                .get_cell(93, 5)
                .unwrap()
                .formula_metadata()
                .unwrap()
                .pending_result
        };
        assert!(!pending(&book));
        let mut edit = book.edit().unwrap();
        // ValDat, a named input to RepLag!F94.
        edit.set_value(0, Reference::new(11, 4).unwrap(), Value::Number(30000.))
            .unwrap();
        let (changed, patch) = edit.commit().unwrap().into_parts();
        assert!(pending(&changed));
        let restored = changed
            .apply_semantic(patch.inverse().semantic())
            .unwrap()
            .into_package();
        assert!(!pending(&restored));
        let exact = changed.apply(&patch.inverse()).unwrap().into_package();
        assert!(exact.to_bytes().unwrap() == book.to_bytes().unwrap());
    }

    #[test]
    fn moving_tabs_without_spans_skips_result_graph() {
        let book = workbook();
        let mut edit = book.edit().unwrap();
        let mut order: Vec<Selector<'_>> = (0usize..18).map(Into::into).collect();
        order.rotate_right(1);
        FULL_SCANS.set(0);
        edit.reorder_sheets(&order).unwrap();
        edit.commit().unwrap();
        assert_eq!(FULL_SCANS.get(), 0);
    }
}
