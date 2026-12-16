//! Dependencies of a physical worksheet delta on the workbook vocabulary.

use super::{Result, SharedStrings, Text, Workbook, WorksheetKind, allocation, codec, has_grid};
use crate::Error;
use crate::cell::SharedStringKey;
use crate::raw::strings::edit::{self, Reference};
use crate::workbook::edit::{Change, GraphAction, Patch, State};
use std::collections::BTreeMap;
use std::sync::Arc;

/// Both immutable endpoints already belong to the patch. Select only the
/// items the edit used from those images, and compare the high references
/// lazily on replay so a direct edit does not walk every worksheet.
#[derive(Clone, Debug)]
pub(in crate::workbook::edit) struct Guard {
    indexes: Box<[usize]>,
    appended: bool,
    pub(super) counts: Option<(usize, usize)>,
}

impl Guard {
    pub(super) fn new(mut indexes: Vec<usize>, appended: bool) -> Option<Self> {
        if indexes.is_empty() {
            return None;
        }
        indexes.sort_unstable();
        indexes.dedup();
        Some(Self {
            indexes: indexes.into_boxed_slice(),
            appended,
            counts: None,
        })
    }

    pub(in crate::workbook::edit) fn retained_bytes(&self) -> usize {
        size_of_val(self.indexes.as_ref())
    }

    pub(in crate::workbook::edit) fn inverse(&self) -> Self {
        Self {
            indexes: self.indexes.clone(),
            appended: self.appended,
            counts: self.counts.map(|(before, after)| (after, before)),
        }
    }

    pub(in crate::workbook::edit) fn rebase(
        &mut self,
        expected: &Workbook,
        target: &Workbook,
        recipient: &Workbook,
        patch: &mut Patch,
    ) -> Result<()> {
        if Arc::ptr_eq(&expected.inner, &recipient.inner) {
            return Ok(());
        }
        let source = &expected.inner;
        let actual = &recipient.inner;
        let conflict = || Error::PatchConflict {
            part: source
                .shared_strings_uri
                .as_ref()
                .unwrap_or(&source.workbook_uri)
                .to_string(),
        };
        let same = crate::workbook::package::same_shared_string_table(
            expected,
            &actual.package,
            actual.shared_strings_uri.as_ref(),
        )?;
        let before = source.shared_strings()?.unwrap_or_default();
        let current = actual
            .shared_strings()
            .map_err(|_| conflict())?
            .unwrap_or_default();
        let after = target.inner.shared_strings()?.unwrap_or_default();
        if !self.appended && before.len() < current.len() {
            self.restore_missing(patch, target, recipient, before.len(), current.len())
                .map_err(|_| conflict())?;
        }
        let additions = self
            .output_slots(patch, expected, before, current, after.len())
            .map_err(|_| conflict())?;
        // New slots are outputs of the patch. Only existing items and
        // dangling inputs are preconditions on the recipient's vocabulary.
        if !same {
            if self
                .indexes
                .iter()
                .any(|&i| before.get(i) != current.get(i) && additions.binary_search(&i).is_err())
            {
                return Err(conflict());
            }
            let prefix = before.len().min(current.len());
            let existing = &self.indexes[..self.indexes.partition_point(|&i| i < prefix)];
            if !existing.is_empty()
                && let (Some(left), Some(right)) =
                    (&source.shared_strings_uri, &actual.shared_strings_uri)
                && !edit::matching_items(
                    source.package.get_part(left)?.blob(),
                    actual.package.get_part(right)?.blob(),
                    existing,
                )
                .map_err(|_| conflict())?
            {
                return Err(conflict());
            }
        }
        let Some((old, new)) = self.counts else {
            return Ok(());
        };
        let uri = actual.shared_strings_uri.as_ref().ok_or_else(conflict)?;
        let mut keep_tail = false;
        if !additions.is_empty() {
            // Disjoint appends can occupy the old slots. Never assign any
            // index that a previously unresolved cell could then consume.
            let original = high_references(expected, before.len()).map_err(|_| conflict())?;
            let received = high_references(recipient, current.len()).map_err(|_| conflict())?;
            let end = current
                .len()
                .checked_add(additions.len())
                .ok_or_else(conflict)?;
            if original != received || received.values().flatten().any(|r| r.index < end) {
                return Err(conflict());
            }
            self.appended = true;
            if !additions.iter().copied().eq(current.len()..end) {
                self.relocate(patch, target, recipient, &additions, current.len())
                    .map_err(|_| conflict())?;
            }
        } else if self.appended {
            // Truncate only the original suffix with its exact consumers.
            // Otherwise undo just the worksheet edits and their counts.
            keep_tail = current.len() != before.len()
                || high_references(expected, after.len()).map_err(|_| conflict())?
                    != high_references(recipient, after.len()).map_err(|_| conflict())?;
            self.appended = !keep_tail;
        }

        // The absolute reference count belongs to the recipient. Reuse
        // exact bytes for the original endpoints (including stale hints on
        // undo), otherwise carry only this edit's delta across to its table.
        let census = *SharedStrings::new(recipient)
            .census(uri, current.len())
            .map_err(|_| conflict())?;
        let count = census.references.count;
        if same && count == old && !keep_tail {
            return Ok(());
        }
        let next = if new >= old {
            count.checked_add(new - old)
        } else {
            count.checked_sub(old - new)
        }
        .ok_or_else(conflict)?;
        self.counts = Some((count, next));
        let mut rebased = std::mem::take(&mut patch.parts).into_vec();
        rebased.retain(|part| Some(&part.uri) != source.shared_strings_uri.as_ref());
        if self.appended || next != count || !census.hints_match {
            let limits = actual.package.read_limits();
            codec::compose_part_optional(&mut rebased, recipient, uri, |xml| {
                let publish = |bytes: &[u8], values: &[Text], original: usize| {
                    edit::publish(bytes, next, values, original, &limits, false)
                        .map(|(xml, _)| Some(xml))
                };
                if !self.appended {
                    return publish(xml, current, current.len());
                }
                if additions.is_empty() {
                    let shortened = edit::remove_appended(xml, after.len(), before.len())
                        .map_err(|_| conflict())?;
                    return publish(&shortened, &current[..after.len()], after.len());
                }
                let mut values = Vec::new();
                values
                    .try_reserve_exact(current.len().saturating_add(additions.len()))
                    .map_err(|e| allocation("replayed shared-string table", e))?;
                values.extend_from_slice(current);
                values.extend(additions.iter().map(|&index| after[index].clone()));
                publish(xml, &values, current.len())
            })?;
        }
        patch.parts = rebased.into_boxed_slice();
        Ok(())
    }

    // On undo of a structural removal, an index that used to read
    // empty may now name a real string. Move only those missing slots
    // past the recipient's vocabulary, leaving its existing cells alone.
    fn restore_missing(
        &mut self,
        patch: &mut Patch,
        target: &Workbook,
        recipient: &Workbook,
        before: usize,
        current: usize,
    ) -> Result<()> {
        if !patch
            .changes
            .iter()
            .any(|c| matches!(c, Change::Create { .. }))
            || patch.changes.iter().any(|c| c.cell().is_some())
        {
            return Ok(());
        }
        let occupied = self.slots(before, current)?;
        if !occupied.is_empty() {
            let unused = self
                .indexes
                .last()
                .copied()
                .unwrap_or_default()
                .checked_add(1)
                .ok_or_else(|| super::invalid("shared-string index overflow"))?
                .max(current);
            self.relocate(patch, target, recipient, &occupied, unused)?;
        }
        Ok(())
    }

    fn slots(&self, from: usize, to: usize) -> Result<Vec<usize>> {
        if from >= to {
            return Ok(Vec::new());
        }
        let start = self.indexes.partition_point(|&i| i < from);
        let end = self.indexes.partition_point(|&i| i < to);
        let mut result = Vec::new();
        result
            .try_reserve_exact(end - start)
            .map_err(|e| allocation("shared-string output slots", e))?;
        result.extend_from_slice(&self.indexes[start..end]);
        Ok(result)
    }

    /// An earlier undo can also remove an item reused by a later set. It
    /// is safe to publish that plain text again if it is exclusively an
    /// output, the surviving table is a prefix and no reference can change
    /// meaning. An input or rich item must still match the original.
    fn output_slots(
        &self,
        patch: &Patch,
        expected: &Workbook,
        before: &[Text],
        current: &[Text],
        after_len: usize,
    ) -> Result<Vec<usize>> {
        if self.counts.is_none() || after_len < before.len() {
            return Ok(Vec::new());
        }
        let additions = self.slots(before.len().min(current.len()), after_len)?;
        let missing = &additions[..additions.partition_point(|&i| i < before.len())];
        if missing.is_empty() {
            return Ok(additions);
        }
        let invalid = || super::invalid("shared-string input is missing");
        if !before.starts_with(current) {
            return Err(invalid());
        }
        let mut written = Vec::new();
        written
            .try_reserve_exact(missing.len())
            .map_err(|e| allocation("reused shared-string slots", e))?;
        written.resize(missing.len(), false);
        let position = |state: &State| match state {
            State::Cell {
                shared_string: Some(key),
                ..
            } => missing.binary_search(&key.raw()).ok(),
            _ => None,
        };
        for (_, old, new) in patch.changes.iter().filter_map(Change::cell) {
            if position(old).is_some() {
                return Err(invalid());
            }
            if let Some(pos) = position(new) {
                written[pos] = true;
            }
        }
        let owner = &expected.inner;
        let uri = owner.shared_strings_uri.as_ref().ok_or_else(invalid)?;
        let plain = owner.plain_shared_strings.get_or_try_init(|| {
            edit::plain_index(owner.package.get_part(uri)?.blob(), before)
                .map(super::PlainIndex::new)
        })?;
        if written.contains(&false) || missing.iter().any(|&i| plain.get(&before[i]) != Some(&i)) {
            return Err(invalid());
        }
        Ok(additions)
    }

    /// Rebind both the serialized references and the private keys of the
    /// returned patch, so inverse, redo and durable snapshots agree.
    fn relocate(
        &mut self,
        patch: &mut Patch,
        target: &Workbook,
        recipient: &Workbook,
        slots: &[usize],
        start: usize,
    ) -> Result<()> {
        start
            .checked_add(slots.len())
            .ok_or_else(|| super::invalid("shared-string index overflow"))?;
        let floor = slots[0].min(start);
        let shift = |i| slots.binary_search(&i).ok().map(|pos| start + pos);
        let grid = |uri: &litchi_opc::PackURI| {
            target
                .inner
                .sheets
                .iter()
                .any(|sheet| &sheet.part_uri == uri && has_grid(sheet.kind))
        };
        let limits = recipient.inner.package.read_limits();
        for change in &mut patch.parts {
            if self.appended
                && grid(&change.uri)
                && let Some(xml) = edit::relocate(&change.after, floor, shift, &limits)?
            {
                if change.after_source.is_some() {
                    return Err(super::invalid("cannot relocate a source-checked worksheet"));
                }
                change.after = Arc::new(xml);
            }
        }
        for change in &mut patch.graph {
            if change.action == GraphAction::Add
                && grid(change.part.partname())
                && let Some(xml) = edit::relocate(change.part.blob(), floor, shift, &limits)?
            {
                change.part.set_blob(xml);
            }
        }
        for change in &mut patch.changes {
            if let Change::Cell {
                after:
                    State::Cell {
                        shared_string: Some(key),
                        ..
                    },
                ..
            } = change
                && let Some(new) = shift(key.raw())
            {
                *key = SharedStringKey::new(new, Arc::clone(&target.inner.shared_string_lineage));
            }
        }
        for index in &mut self.indexes {
            if let Some(new) = shift(*index) {
                *index = new;
            }
        }
        self.indexes.sort_unstable();
        Ok(())
    }
}

/// Use part identity and coordinates, independent of sheet order. A sheet
/// with no reference in the affected range contributes no dependency.
fn high_references(book: &Workbook, from: usize) -> Result<BTreeMap<&str, Vec<Reference>>> {
    let mut result = BTreeMap::new();
    for sheet in &book.inner.sheets {
        if sheet.kind == WorksheetKind::Unknown {
            return Err(super::invalid("unknown shared-string reference scope"));
        }
        if has_grid(sheet.kind) {
            let xml = book.inner.package.get_part(&sheet.part_uri)?.blob();
            let refs = edit::append_references(xml, from)?;
            if !refs.is_empty() {
                result.insert(sheet.part_uri.as_str(), refs);
            }
        }
    }
    Ok(result)
}
