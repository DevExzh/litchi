//! Keep the column names of worksheet tables equal to their heading cells.

use super::{Action, Address, BTreeMap, Content, PartChange, Payload, SheetActions, Workbook, raw};
use crate::Result;
use crate::cell::Value;
use crate::error::{Error, malformed};
use crate::sheet::key;
use crate::workbook::name_use::{CatalogChange, ColumnUse};
use crate::workbook::worksheet::related_names;
use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::PackURI;
use litchi_opc::constants::relationship_type as rt;
use quick_xml::events::Event;
use std::collections::HashSet;
use std::sync::Arc;

#[cold]
fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "table_heading", reason)
}

/// The visible heading row of one table.
#[derive(Debug, Clone)]
struct Heading {
    uri: PackURI,
    table: String,
    start: Address,
    source: Vec<String>,
    names: Vec<String>,
    /// The columns that formulas name, read when a column is first renamed.
    used: Option<Vec<bool>>,
}

/// The tables with a visible heading row on one worksheet.
#[derive(Debug, Clone, Default)]
pub(super) struct Headings(Vec<Heading>);

impl Headings {
    pub(super) fn load(base: &Workbook, position: usize) -> Self {
        let package = &base.inner.package;
        let mut found = Vec::new();
        let uris = base
            .inner
            .sheets
            .get(position)
            .and_then(|data| package.get_part(&data.part_uri).ok())
            .and_then(|part| related_names(part.rels(), &[rt::TABLE, rt::STRICT_TABLE]).ok())
            .unwrap_or_default();
        for uri in uris {
            // A cell edit does not depend on a table that cannot be read.
            if let Ok(part) = package.get_part(&uri)
                && let Ok(Some(table)) = crate::parse_table_xml(part.blob())
                && let Ok(Some(area)) = table.header_range()
            {
                let source: Vec<_> = table.columns.iter().map(|c| c.heading()).collect();
                found.push(Heading {
                    uri,
                    table: table.display_name,
                    start: area.start(),
                    names: source.clone(),
                    source,
                    used: None,
                });
            }
        }
        Self(found)
    }

    /// Check one heading before it is staged, given the headings that this
    /// edit has already changed. Returns whether the cell is a heading;
    /// other cells are accepted.
    pub(super) fn check(
        &mut self,
        base: &Workbook,
        at: Address,
        content: Option<&Content>,
    ) -> Result<bool> {
        for heading in &mut self.0 {
            if let Some(i) = heading.column(at) {
                let before = std::mem::replace(&mut heading.names[i], caption(content)?);
                if let Err(error) = heading.validate(base) {
                    heading.names[i] = before;
                    return Err(error);
                }
                return Ok(true);
            }
        }
        Ok(false)
    }
}

impl Heading {
    fn column(&self, at: Address) -> Option<usize> {
        let i = at.column().get().checked_sub(self.start.column().get())? as usize;
        (at.row() == self.start.row() && i < self.names.len()).then_some(i)
    }

    #[cold]
    fn validate(&mut self, base: &Workbook) -> Result<()> {
        if self.names == self.source {
            return Ok(());
        }
        let mut seen = HashSet::new();
        if !self.names.iter().all(|name| seen.insert(key(name))) {
            return Err(refused("another column of the table already has this name"));
        }
        let renamed = |i: usize| key(&self.names[i]) != key(&self.source[i]);
        if !(0..self.names.len()).any(renamed) {
            return Ok(());
        }
        if self.used.is_none() {
            let columns = ColumnUse::new(&self.table, &self.source);
            CatalogChange::column_dependency(
                &base.inner.package,
                &base.inner.defined_names,
                &columns,
            )
            .map_err(|_| refused("the formulas that may use this table column cannot be read"))?;
            self.used = Some(columns.into_used());
        }
        let used = self.used.as_deref().unwrap_or_default();
        if used.iter().enumerate().any(|(i, used)| *used && renamed(i)) {
            return Err(refused(
                "a formula or a slicer uses this table column; change it before the heading",
            ));
        }
        Ok(())
    }

    /// The table part with the changed column names; other bytes are kept.
    #[cold]
    fn rewrite(&self, xml: &[u8]) -> Result<Vec<u8>> {
        let mut output = Vec::with_capacity(xml.len() + 64);
        let mut copied = 0;
        let mut column = 0;
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            match reader.read_event().map_err(malformed)? {
                Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"tableColumn" => {
                    let i = column;
                    column += 1;
                    if self.names.get(i) == self.source.get(i) {
                        continue;
                    }
                    let end = reader.buffer_position() as usize;
                    for a in e.checked_attributes() {
                        let a = a.map_err(malformed)?;
                        if a.key.as_ref() == b"name" {
                            // The value borrows the source part.
                            let start = a.value.as_ptr() as usize - xml.as_ptr() as usize;
                            debug_assert!(start < end);
                            output.extend_from_slice(&xml[copied..start]);
                            let name = encoded(&self.names[i]);
                            output.extend_from_slice(quick_xml::escape::escape(&name).as_bytes());
                            copied = start + a.value.len();
                        }
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        output.extend_from_slice(&xml[copied..]);
        Ok(output)
    }
}

/// A column name as Excel stores it, with control characters escaped.
pub(crate) fn encoded(name: &str) -> String {
    raw::strings::encode_spreadsheet_text(name)
        .replace('\n', "_x000a_")
        .replace('\t', "_x0009_")
}

fn caption(content: Option<&Content>) -> Result<String> {
    let text = match content {
        Some(Content::Value(value)) => match value {
            Value::Text(text) => text.as_str(),
            Value::Number(number) => number.as_str(),
            Value::Date(date) => date.as_str(),
            Value::Error(error) => error.as_str(),
            Value::Bool(true) => "TRUE",
            Value::Bool(false) => "FALSE",
        },
        Some(Content::Formula(_)) => {
            return Err(refused("a table heading is text and cannot hold a formula"));
        },
        None => "",
    };
    checked(text)
}

fn checked(text: &str) -> Result<String> {
    if text.is_empty() {
        return Err(refused("a table heading cannot be empty"));
    }
    if text.encode_utf16().count() > 255 {
        return Err(refused("a table heading has at most 255 characters"));
    }
    Ok(text.to_owned())
}

/// Store changed heading cells as text and rename their table columns.
pub(super) fn lower(
    base: &Workbook,
    checked_headings: &mut BTreeMap<usize, Headings>,
    sheets: &mut BTreeMap<usize, SheetActions>,
    parts: &mut Vec<PartChange>,
) -> Result<()> {
    for (position, actions) in sheets {
        if actions.cells.is_empty() {
            continue;
        }
        let headings = checked_headings
            .remove(position)
            .unwrap_or_else(|| Headings::load(base, *position));
        for mut heading in headings.0 {
            heading.names.clone_from(&heading.source);
            let end = Address::at(
                heading.start.row().get(),
                heading.start.column().get() + heading.names.len() as u32 - 1,
            )?;
            for (at, action) in actions.cells.range_mut(heading.start..=end) {
                let name = match action {
                    Action::Remove => caption(None)?,
                    Action::Update { payload: None, .. }
                    | Action::Update {
                        payload: Some(Payload::Cache(_)),
                        ..
                    } => continue,
                    Action::Update {
                        payload: Some(payload),
                        ..
                    } => {
                        let name = match &*payload {
                            Payload::Set(content) => caption(Some(content))?,
                            Payload::SharedString { text, .. } => checked(text.as_str())?,
                            Payload::Rich(text) => checked(&text.text())?,
                            Payload::SharedFormula { .. } => {
                                return Err(refused(
                                    "a table heading is text and cannot hold a formula",
                                ));
                            },
                            _ => caption(None)?,
                        };
                        if !matches!(
                            payload,
                            Payload::SharedString { .. }
                                | Payload::Rich(_)
                                | Payload::Set(Content::Value(Value::Text(_)))
                        ) {
                            *payload = Payload::Set(Content::Value(Value::text(name.as_str())));
                        }
                        name
                    },
                };
                if let Some(i) = heading.column(*at) {
                    heading.names[i] = name;
                }
            }
            heading.validate(base)?;
            if heading.names != heading.source {
                let before = base.inner.package.get_part(&heading.uri)?.blob_arc();
                parts.push(PartChange {
                    after: Arc::new(heading.rewrite(&before)?),
                    before,
                    uri: heading.uri,
                    before_source: None,
                    after_source: None,
                });
            }
        }
    }
    Ok(())
}
