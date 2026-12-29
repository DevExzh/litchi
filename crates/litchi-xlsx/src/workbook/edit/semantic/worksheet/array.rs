//! A classic array owns its entire result rectangle, including empty cells.

use super::{Action, Address, Cell, Content, Error, Payload, Rect, Result, Sheet, invalid};
use crate::Value;
use crate::formula::{Cache, Formula, Kind};
use litchi_core::edit::RefusalKind;
use std::collections::btree_map::Entry;

impl Sheet<'_> {
    // Bounded setters otherwise erase an equal value before the transaction
    // can distinguish a range edit from a partial scalar assignment.
    pub(super) fn array_member(&self, at: Address) -> Result<bool> {
        let Some(sheet) = self.edit.base.sheet(self.position)? else {
            return Ok(false);
        };
        Ok(sheet.array_at(at)?.is_some())
    }

    /// Stage one classic array or clear its entire output. Results are in
    /// row-major order, or empty when calculation is deferred to Excel.
    /// The caller supplies a bounded rectangle in an isolated edit.
    #[doc(hidden)]
    pub fn edit_array(
        &mut self,
        area: Rect,
        expression: Option<&str>,
        results: &[Value],
        remove: bool,
    ) -> Result<()> {
        let sheet = self
            .edit
            .base
            .sheet(self.position)?
            .ok_or_else(|| invalid("missing worksheet"))?;
        let store = sheet.store()?;
        let start = area.start();
        if let Some(Cell::Formula(old)) = store.entry(start).map(|s| &s.cell)
            && matches!(old.kind(), Kind::Array { .. })
            && old.kind().result_range() == Some(area)
            && expression == Some(old.text())
        {
            return Ok(());
        }
        let count = u64::from(area.rows()) * u64::from(area.columns());
        if (!results.is_empty() && results.len() as u64 != count)
            || (remove && expression.is_some())
        {
            return Err(invalid("array formula and results disagree"));
        }
        if expression.is_some() && count > 1 {
            for table in sheet.tables()? {
                if crate::merge::overlaps(table.table().range()?, area) {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "arrayformula",
                        "a multi-cell array cannot overlap a table",
                    ));
                }
            }
        }
        // A missing result requests recalculation. Never let an optional
        // calculated cache make an otherwise writable worksheet too large.
        let results = if let Some(text) = expression
            && !results.is_empty()
            && !fits(&sheet, text, results)?
        {
            &[]
        } else {
            results
        };
        let mut anchor = if let Some(text) = expression {
            let formula = Formula::new(text)?;
            Some(Formula::parsed(
                formula.text().to_owned(),
                Kind::Array {
                    range: Some(area.a1().into()),
                },
                results.first().cloned().map(Cache::stored),
            ))
        } else {
            None
        };
        let mut values = results.iter();
        for row in start.row().get()..area.end().0 {
            for col in start.column().get()..area.end().1 {
                let at = Address::at(row, col)?;
                if store
                    .entry(at)
                    .is_some_and(|s| s.cell_metadata.is_some() || s.value_metadata.is_some())
                {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "arrayformula",
                        "cannot replace a dynamic array or cell metadata",
                    ));
                }
                let value = values.next();
                if let Some(value) = value {
                    value.validate_for_write()?;
                }
                if let Some(formula) = anchor.take() {
                    let content = Content::Formula(formula);
                    self.edit.preflight_cell_capture(
                        self.position,
                        at,
                        content.retained_bytes().saturating_add(area.a1().len()),
                    )?;
                    match self.edit.actions(self.position).entry(at) {
                        Entry::Vacant(entry) => {
                            entry.insert(Action::set(content));
                        },
                        Entry::Occupied(mut entry) => {
                            entry.get_mut().set_payload(Payload::Set(content))
                        },
                    }
                } else if let Some(value) = value {
                    self.set(at, value.clone())?;
                } else if remove {
                    self.remove(at)?;
                } else {
                    self.clear(at)?;
                }
            }
        }
        self.edit
            .sheets
            .entry(self.position)
            .or_default()
            .array_edit = Some(area);
        Ok(())
    }
}

impl crate::Worksheet {
    /// The array owning a cell, including a follower with no stored value.
    /// Build the index only for an edit of a sheet containing array anchors.
    #[doc(hidden)]
    pub fn array_at(&self, at: Address) -> Result<Option<Rect>> {
        if matches!(self.data.scalar_rows.get(), Some(Some(_))) {
            return Ok(None);
        }
        self.store_for_cell(at)?.array_at(at)
    }
}

impl crate::cell::Store {
    pub(crate) fn array_at(&self, at: Address) -> Result<Option<Rect>> {
        let Some(index) = &self.arrays else {
            return Ok(None);
        };
        if let Some(index) = index.get() {
            return Ok(index.containing(at));
        }
        let areas = self.entries().iter().filter_map(|entry| {
            let Cell::Formula(f) = &entry.cell else {
                return None;
            };
            matches!(f.kind(), Kind::Array { .. }).then(|| {
                f.kind()
                    .result_range()
                    .unwrap_or(Rect::single(entry.address))
            })
        });
        let ranges = crate::merge::Index::new(areas.collect())?;
        Ok(index.get_or_init(|| ranges).containing(at))
    }
}

/// Bound the serialized worksheet, including SpreadsheetML escapes, XML
/// entities and newly materialized row, cell and payload elements. Existing
/// records are charged in full even if the edit replaces their contents.
fn fits(sheet: &crate::Worksheet, text: &str, values: &[Value]) -> Result<bool> {
    use crate::raw::{strings::encode_spreadsheet_text, web::MAX_XML_BYTES};
    use litchi_core::xml::escape_xml;
    let source = sheet.owner.package.get_part(&sheet.data.part_uri)?;
    let mut remaining = MAX_XML_BYTES
        .saturating_sub(source.blob().len())
        .saturating_sub(escape_xml(text).len() + 256);
    for value in values {
        if value.validate_for_write().is_err() {
            return Ok(false);
        }
        let size = match value {
            Value::Text(s) => escape_xml(&encode_spreadsheet_text(s)).len(),
            Value::Number(n) => n.as_str().len(),
            Value::Date(d) => d.as_str().len(),
            Value::Bool(_) | Value::Error(_) => 32,
        };
        let Some(next) = remaining.checked_sub(size + 128) else {
            return Ok(false);
        };
        remaining = next;
    }
    Ok(true)
}
