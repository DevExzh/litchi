//! Lower plain text to workbook-local shared items before either worksheet
//! writer runs. The sheet and vocabulary images are published by one patch.

use super::{
    Action, Change, Content, PartChange, Payload, Result, SheetActions, Workbook, allocation,
    codec, invalid, raw,
};
use crate::WorksheetKind;
use crate::cell::{Text, Value};
use crate::raw::strings::edit::References;
use crate::workbook::model::{PlainIndex, StringCensus};
use std::collections::HashMap;
use std::sync::Arc;

mod guard;
pub(super) use guard::Guard;

fn has_grid(kind: WorksheetKind) -> bool {
    matches!(
        kind,
        WorksheetKind::Worksheet | WorksheetKind::Macro | WorksheetKind::Dialog
    )
}

impl Workbook {
    /// Count the final staged references once, even when invalidation and
    /// a subsequent grid shift both remove shared strings.
    pub(crate) fn reconcile_staged_strings(
        &self,
        staged: &mut crate::part_edit::Staged,
    ) -> Result<()> {
        let Some(uri) = &self.inner.shared_strings_uri else {
            return Ok(());
        };
        let mut references = References::default();
        for sheet in self.inner.sheets.iter().filter(|s| has_grid(s.kind)) {
            references.include(raw::strings::edit::scan_references(
                staged.blob(&sheet.part_uri)?,
                usize::MAX,
            )?)?;
        }
        let items = self
            .inner
            .shared_strings()?
            .ok_or_else(|| invalid("missing shared-string table"))?;
        let original = staged.blob(uri)?;
        if !raw::strings::edit::counts_match(original, references.count, items.len())? {
            let bytes = raw::strings::edit::rewrite(
                original,
                references.count,
                items,
                items.len(),
                &self.inner.package.read_limits(),
            )?;
            staged.replace_blob(uri, bytes)?;
        }
        Ok(())
    }
}

/// Validation of the actual appended bytes, scoped to a single candidate.
/// A later composition that replaces this part invalidates the proof.
pub(super) struct Appended {
    bytes: Arc<Vec<u8>>,
    values: Vec<Text>,
    index: Option<PlainIndex>,
}

impl Appended {
    pub(super) fn adopt(self, target: &Workbook) {
        let owner = &target.inner;
        if let Some(uri) = owner.shared_strings_uri.as_ref()
            && let Ok(part) = owner.package.get_part(uri)
            && Arc::ptr_eq(&part.blob_arc(), &self.bytes)
        {
            let _ = owner
                .shared_strings_tolerance
                .set(crate::leniency::ToleranceReport::default());
            let _ = owner.shared_strings.set(Arc::new(self.values));
            if let Some(index) = self.index {
                let _ = owner.plain_shared_strings.set(index);
            }
        }
    }
}

pub(super) struct SharedStrings<'a> {
    base: &'a Workbook,
    values: Option<Vec<Text>>,
    added: HashMap<Text, usize>,
    reference_delta: isize,
    grid_indexes: Vec<usize>,
}

impl<'a> SharedStrings<'a> {
    pub(super) fn new(base: &'a Workbook) -> Self {
        Self {
            base,
            values: None,
            added: HashMap::new(),
            reference_delta: 0,
            grid_indexes: Vec::new(),
        }
    }

    pub(super) fn lower(&mut self, sheet: &mut SheetActions) -> Result<()> {
        let Some(uri) = self.base.inner.shared_strings_uri.as_ref() else {
            return Ok(());
        };
        for action in sheet.cells.values_mut() {
            if let Action::Update {
                payload: Some(payload),
                ..
            } = action
                && let Payload::Set(Content::Value(Value::Text(text))) = payload
            {
                let owner = &self.base.inner;
                let source = owner
                    .shared_strings()?
                    .ok_or_else(|| invalid("missing shared-string table"))?;
                let plain = owner.plain_shared_strings.get_or_try_init(|| {
                    raw::strings::edit::plain_index(owner.package.get_part(uri)?.blob(), source)
                        .map(PlainIndex::new)
                })?;
                let index = if let Some(index) = plain.get(text).or_else(|| self.added.get(text)) {
                    *index
                } else {
                    let next = self.values.as_ref().map_or(source.len(), Vec::len);
                    if self
                        .census(uri, source.len())?
                        .references
                        .first_missing
                        .is_some_and(|index| next >= index)
                    {
                        // Keep the plain inline payload. No new table index may
                        // change a cell outside the requested transaction.
                        continue;
                    }
                    let values = if let Some(values) = &mut self.values {
                        values
                    } else {
                        let mut values = Vec::new();
                        values
                            .try_reserve_exact(source.len())
                            .map_err(|e| allocation("projected shared-string table", e))?;
                        values.extend_from_slice(source);
                        self.values.insert(values)
                    };
                    let index = values.len();
                    values
                        .try_reserve(1)
                        .map_err(|e| allocation("projected shared-string table", e))?;
                    values.push(text.clone());
                    self.added
                        .try_reserve(1)
                        .map_err(|e| allocation("new shared-string indexes", e))?;
                    self.added.insert(text.clone(), index);
                    index
                };
                *payload = Payload::SharedString {
                    index,
                    text: text.clone(),
                };
            }
        }
        Ok(())
    }

    pub(super) fn strings(&self) -> Result<Option<&[Text]>> {
        match &self.values {
            Some(values) => Ok(Some(values)),
            None => self.base.inner.shared_strings(),
        }
    }

    pub(super) fn adjust(&mut self, before: usize, after: usize) -> Result<()> {
        let delta = isize::try_from(after)
            .ok()
            .zip(isize::try_from(before).ok())
            .and_then(|(a, b)| a.checked_sub(b))
            .ok_or_else(|| invalid("shared-string reference count overflow"))?;
        self.reference_delta = self
            .reference_delta
            .checked_add(delta)
            .ok_or_else(|| invalid("shared-string reference count overflow"))?;
        Ok(())
    }

    /// Scalar-to-scalar changes already carry the resolved physical string
    /// identity at both endpoints. Formula caches and structural edits use
    /// the worksheet census.
    pub(super) fn adjust_cells(&mut self, changes: &[Change]) -> Result<bool> {
        let mut before = 0;
        let mut after = 0;
        for (_, old, new) in changes.iter().filter_map(Change::cell) {
            let refs = |state: &super::State| match state {
                super::State::Missing => Some(0),
                // The tolerant reader also exposes unresolved references as
                // empty text. Only the XML distinguishes those from inline text.
                super::State::Cell {
                    content: crate::Cell::Value(Value::Text(text)),
                    shared_string: None,
                    ..
                } if text.as_str().is_empty() => None,
                super::State::Cell {
                    content: crate::Cell::Value(_),
                    shared_string,
                    ..
                } => Some(usize::from(shared_string.is_some())),
                _ => None,
            };
            let (Some(a), Some(b)) = (refs(old), refs(new)) else {
                return Ok(false);
            };
            before += a;
            after += b;
        }
        self.adjust(before, after)?;
        Ok(true)
    }

    pub(super) fn worksheet(&mut self, before: Option<&[u8]>, after: Option<&[u8]>) -> Result<()> {
        let references = |xml: Option<&[u8]>| {
            xml.map_or_else(
                || Ok(Vec::new()),
                |bytes| raw::strings::edit::grid_references(bytes, 0),
            )
        };
        let old = references(before)?;
        let new = references(after)?;
        if old == new {
            return Ok(());
        }
        // A zero count delta can still detach a dangling index. Preserve
        // the identities that enter or leave the grid in either direction.
        for (items, other) in [(&old, &new), (&new, &old)] {
            for item in items {
                if other.binary_search(item).is_err() {
                    self.grid_indexes
                        .try_reserve(1)
                        .map_err(|e| allocation("worksheet string dependencies", e))?;
                    self.grid_indexes.push(item.index);
                }
            }
        }
        let old_len = self.base.inner.shared_strings()?.map_or(0, <[Text]>::len);
        let new_len = self.values.as_ref().map_or(old_len, Vec::len);
        self.adjust(
            old.iter().filter(|r| r.index < old_len).count(),
            new.iter().filter(|r| r.index < new_len).count(),
        )
    }

    fn census(&self, uri: &litchi_opc::PackURI, table_len: usize) -> Result<&StringCensus> {
        let owner = &self.base.inner;
        owner.string_references.get_or_try_init(|| {
            let mut total = References::default();
            if owner
                .sheets
                .iter()
                .any(|sheet| sheet.kind == WorksheetKind::Unknown)
            {
                total.first_missing = Some(table_len);
            }
            for sheet in owner.sheets.iter().filter(|s| has_grid(s.kind)) {
                let refs = match sheet.scalar_rows.get().and_then(|r| r.as_deref()) {
                    Some(index) => References {
                        count: index.shared_references,
                        first_missing: None,
                    },
                    None => raw::strings::edit::scan_references(
                        owner.package.get_part(&sheet.part_uri)?.blob(),
                        table_len,
                    )?,
                };
                total.include(refs)?;
            }
            let hints_match = raw::strings::edit::counts_match(
                owner.package.get_part(uri)?.blob(),
                total.count,
                table_len,
            )?;
            Ok(StringCensus {
                references: total,
                hints_match,
            })
        })
    }

    pub(super) fn publish(
        mut self,
        parts: &mut Vec<PartChange>,
        changes: &[Change],
    ) -> Result<(Option<StringCensus>, Option<Guard>, Option<Appended>)> {
        fn shared_key(state: &super::State) -> Option<&crate::cell::SharedStringKey> {
            match state {
                super::State::Cell { shared_string, .. } => shared_string.as_ref(),
                super::State::Missing => None,
            }
        }
        let mut changed_key = false;
        for (_, before, after) in changes.iter().filter_map(Change::cell) {
            let keys = [shared_key(before), shared_key(after)];
            changed_key |= keys[0] != keys[1];
            for key in keys.into_iter().flatten() {
                self.grid_indexes
                    .try_reserve(1)
                    .map_err(|e| allocation("cell string dependencies", e))?;
                self.grid_indexes.push(key.raw());
            }
        }
        self.grid_indexes
            .try_reserve(self.added.len())
            .map_err(|e| allocation("appended string dependencies", e))?;
        self.grid_indexes.extend(self.added.values().copied());
        let mut guard = Guard::new(
            std::mem::take(&mut self.grid_indexes),
            !self.added.is_empty(),
        );
        let same_counts = self.reference_delta == 0 && self.added.is_empty();
        if same_counts && !changed_key {
            return Ok((
                self.base.inner.string_references.get().copied(),
                guard,
                None,
            ));
        }
        let owner = &self.base.inner;
        let uri = owner
            .shared_strings_uri
            .as_ref()
            .ok_or_else(|| invalid("missing shared-string table"))?;
        let original = owner
            .shared_strings()?
            .ok_or_else(|| invalid("missing shared-string table"))?;
        let census = *self.census(uri, original.len())?;
        let mut references = census.references;
        references.count = references
            .count
            .checked_add_signed(self.reference_delta)
            .ok_or_else(|| invalid("invalid shared-string reference count"))?;
        guard
            .as_mut()
            .ok_or_else(|| invalid("missing shared-string dependency"))?
            .counts = Some((census.references.count, references.count));
        if same_counts && census.hints_match {
            return Ok((Some(census), guard, None));
        }
        let values = self.values.as_deref().unwrap_or(original);
        let mut plain = false;
        codec::compose_part_optional(parts, self.base, uri, |source| {
            let original_bytes = owner.package.get_part(uri)?.blob();
            let validated = std::ptr::eq(source, original_bytes)
                && owner
                    .shared_strings_tolerance
                    .get()
                    .is_some_and(crate::leniency::ToleranceReport::is_clean);
            let (result, clean_plain) = raw::strings::edit::publish(
                source,
                references.count,
                values,
                original.len(),
                &owner.package.read_limits(),
                validated,
            )?;
            plain = clean_plain;
            Ok(Some(result))
        })?;
        let appended = if plain
            && let Some(values) = self.values
            && let Some(part) = parts.iter().find(|part| &part.uri == uri)
        {
            Some(Appended {
                bytes: part.after.clone(),
                values,
                index: owner
                    .plain_shared_strings
                    .get()
                    .and_then(|index| index.extended(self.added)),
            })
        } else {
            None
        };
        Ok((
            Some(StringCensus {
                references,
                hints_match: true,
            }),
            guard,
            appended,
        ))
    }
}
