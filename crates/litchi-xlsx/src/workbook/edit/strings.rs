//! Lower plain text to workbook-local shared items before either worksheet
//! writer runs. The sheet and vocabulary images are published by one patch.

use super::{
    Action, Change, Content, PartChange, Payload, Result, SheetActions, Workbook, allocation,
    codec, invalid, raw,
};
use crate::cell::{Text, Value};
use crate::raw::strings::edit::References;
use crate::workbook::model::StringCensus;
use crate::{Error, WorksheetKind};
use std::collections::HashMap;
use std::sync::Arc;

/// The patch already retains both exact workbook images. They supply the
/// table bytes (including rich runs) and the original grids in either
/// direction, so capturing these dependencies costs no per-cell allocation.
#[derive(Clone, Copy, Debug)]
pub(super) enum Guard {
    Table,
    /// Compare references against the vocabulary *before* any append, even
    /// for the inverse. A later reuse of a new item can leave count unchanged.
    Census {
        existing_items: usize,
    },
}

impl Guard {
    pub(super) fn validate(self, expected: &Workbook, recipient: &Workbook) -> Result<()> {
        if Arc::ptr_eq(&expected.inner, &recipient.inner) {
            return Ok(());
        }
        let actual = &recipient.inner;
        let conflict = || Error::PatchConflict {
            part: expected
                .inner
                .shared_strings_uri
                .as_ref()
                .unwrap_or(&expected.inner.workbook_uri)
                .to_string(),
        };
        if !crate::workbook::package::same_shared_string_table(
            expected,
            &actual.package,
            actual.shared_strings_uri.as_ref(),
        )? {
            return Err(conflict());
        }
        let Self::Census { existing_items } = self else {
            return Ok(());
        };
        if expected.inner.sheets.len() != actual.sheets.len() {
            return Err(conflict());
        }
        for (original, other) in expected.inner.sheets.iter().zip(&actual.sheets) {
            if original.part_uri != other.part_uri || original.kind != other.kind {
                return Err(conflict());
            }
            if !has_grid(original.kind) {
                continue;
            }
            let before = expected.inner.package.get_part(&original.part_uri)?.blob();
            let current = actual.package.get_part(&other.part_uri)?.blob();
            if std::ptr::eq(before, current) || before == current {
                continue;
            }
            // The changed parts still have their exact byte preconditions.
            // An unrelated edit on another sheet may preserve all the facts
            // needed to publish this table and its counts.
            let references = |xml: &[u8]| {
                raw::strings::edit::scan_references(xml, existing_items).map_err(|_| conflict())
            };
            if references(before)? != references(current)? {
                return Err(conflict());
            }
        }
        Ok(())
    }
}

fn has_grid(kind: WorksheetKind) -> bool {
    matches!(
        kind,
        WorksheetKind::Worksheet | WorksheetKind::Macro | WorksheetKind::Dialog
    )
}

pub(super) struct SharedStrings<'a> {
    base: &'a Workbook,
    values: Option<Vec<Text>>,
    added: HashMap<Text, usize>,
    reference_delta: isize,
}

impl<'a> SharedStrings<'a> {
    pub(super) fn new(base: &'a Workbook) -> Self {
        Self {
            base,
            values: None,
            added: HashMap::new(),
            reference_delta: 0,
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
        if self.base.inner.shared_strings_uri.is_some() {
            let old_len = self.base.inner.shared_strings()?.map_or(0, <[Text]>::len);
            let new_len = self.values.as_ref().map_or(old_len, Vec::len);
            let count = |xml: Option<&[u8]>, len| {
                xml.map_or(Ok(0), |xml| {
                    raw::strings::edit::scan_references(xml, len).map(|refs| refs.count)
                })
            };
            self.adjust(count(before, old_len)?, count(after, new_len)?)?;
        }
        Ok(())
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
        &self,
        parts: &mut Vec<PartChange>,
        changes: &[Change],
    ) -> Result<(Option<StringCensus>, Option<Guard>)> {
        fn shared_key(state: &super::State) -> Option<&crate::cell::SharedStringKey> {
            match state {
                super::State::Cell { shared_string, .. } => shared_string.as_ref(),
                super::State::Missing => None,
            }
        }
        let same_counts = self.reference_delta == 0 && self.added.is_empty();
        if same_counts
            && !changes
                .iter()
                .filter_map(Change::cell)
                .any(|(_, before, after)| shared_key(before) != shared_key(after))
        {
            let guard = (self.base.inner.shared_strings_uri.is_some()
                && changes.iter().any(|change| change.cell().is_some()))
            .then_some(Guard::Table);
            return Ok((self.base.inner.string_references.get().copied(), guard));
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
        let guard = Some(Guard::Census {
            existing_items: original.len(),
        });
        if same_counts && census.hints_match {
            return Ok((Some(census), guard));
        }
        let mut references = census.references;
        references.count = references
            .count
            .checked_add_signed(self.reference_delta)
            .ok_or_else(|| invalid("invalid shared-string reference count"))?;
        let values = self.values.as_deref().unwrap_or(original);
        codec::compose_part_optional(parts, self.base, uri, |source| {
            let original_bytes = owner.package.get_part(uri)?.blob();
            let validated = std::ptr::eq(source, original_bytes)
                && owner
                    .shared_strings_tolerance
                    .get()
                    .is_some_and(crate::leniency::ToleranceReport::is_clean);
            let result = raw::strings::edit::publish(
                source,
                references.count,
                values,
                original.len(),
                &owner.package.read_limits(),
                validated,
            )?;
            Ok(Some(result))
        })?;
        Ok((
            Some(StringCensus {
                references,
                hints_match: true,
            }),
            guard,
        ))
    }
}
