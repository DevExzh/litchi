//! Dependencies of a physical worksheet delta on the workbook vocabulary.

use super::{
    PartChange, Result, SharedStrings, Text, Workbook, WorksheetKind, allocation, codec, has_grid,
};
use crate::Error;
use crate::raw::strings::edit::{self, Reference};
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
        parts: &mut Box<[PartChange]>,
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
        if !same {
            if self
                .indexes
                .iter()
                .any(|&i| before.get(i) != current.get(i))
            {
                return Err(conflict());
            }
            if let (Some(left), Some(right)) =
                (&source.shared_strings_uri, &actual.shared_strings_uri)
                && !edit::matching_items(
                    source.package.get_part(left)?.blob(),
                    actual.package.get_part(right)?.blob(),
                    &self.indexes,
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
        let after = target.inner.shared_strings()?.ok_or_else(conflict)?;
        if self.appended {
            let boundary = before.len().min(after.len());
            let original = high_references(expected, boundary).map_err(|_| conflict())?;
            let received = high_references(recipient, boundary).map_err(|_| conflict())?;
            if original != received
                || original
                    .values()
                    .flatten()
                    .any(|r| (r.index < before.len()) != (r.index < current.len()))
            {
                return Err(conflict());
            }
            if current.len() != before.len() {
                if after.len() > before.len() || current.len() < before.len() {
                    // New entries must occupy exactly the slots encoded by the patch.
                    return Err(conflict());
                }
                // A later append can leave an unreferenced tail. Undo the
                // cell changes without renumbering the recipient's items.
                // The returned patch and its inverse now only reuse items.
                self.appended = false;
            }
        }

        // The absolute reference count belongs to the recipient. Reuse
        // exact bytes for the original endpoints (including stale hints on
        // undo), otherwise carry only this edit's delta across to its table.
        let census = *SharedStrings::new(recipient)
            .census(uri, current.len())
            .map_err(|_| conflict())?;
        let count = census.references.count;
        if same && count == old {
            return Ok(());
        }
        let next = if new >= old {
            count.checked_add(new - old)
        } else {
            count.checked_sub(old - new)
        }
        .ok_or_else(conflict)?;
        self.counts = Some((count, next));
        let mut rebased = std::mem::take(parts).into_vec();
        rebased.retain(|part| Some(&part.uri) != source.shared_strings_uri.as_ref());
        if self.appended || next != count || !census.hints_match {
            let limits = actual.package.read_limits();
            codec::compose_part_optional(&mut rebased, recipient, uri, |xml| {
                let publish = |bytes: &[u8], values: &[Text], original: usize| {
                    edit::publish(bytes, next, values, original, &limits, false).map(Some)
                };
                if !self.appended {
                    return publish(xml, current, current.len());
                }
                if after.len() < before.len() {
                    let shortened = edit::remove_appended(xml, after.len(), before.len())
                        .map_err(|_| conflict())?;
                    return publish(&shortened, &current[..after.len()], after.len());
                }
                let mut values = Vec::new();
                values
                    .try_reserve_exact(after.len())
                    .map_err(|e| allocation("replayed shared-string table", e))?;
                values.extend_from_slice(current);
                values.extend_from_slice(&after[before.len()..]);
                publish(xml, &values, current.len())
            })?;
        }
        *parts = rebased.into_boxed_slice();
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
