//! Keep worksheet tables in sync with their heading and totals cells.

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
use litchi_sheet::Rect;
use quick_xml::events::Event;
use std::sync::Arc;

#[cold]
fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "table_heading", reason)
}

#[cold]
fn formula() -> Error {
    refused(litchi_sheet::table_heading::FORMULA)
}

/// The rows of one table that supply column properties.
#[derive(Debug, Clone)]
struct Heading {
    uri: PackURI,
    table: String,
    id: u32,
    area: Rect,
    header: bool,
    totals: Vec<crate::TableColumn>,
    source: Vec<String>,
    names: Vec<String>,
    /// The folded `names`, for finding equal headings.
    keys: Vec<Box<str>>,
    /// The columns that formulas name; empty before the formulas are read.
    used: Vec<bool>,
}

/// The tables with visible headings or totals, by worksheet position. A worksheet
/// is `None` until an edit first needs it.
#[derive(Debug, Clone, Default)]
pub(in super::super) struct Headings(Vec<Option<Vec<Heading>>>);

#[inline(never)]
fn load(base: &Workbook, position: usize) -> Vec<Heading> {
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
            && let Ok(Some(mut table)) = crate::parse_table_xml(part.blob())
            && let Ok(header) = table.header_range()
            && (header.is_some() || table.totals_row_count == Some(1))
            && let Ok(area) = table.range()
        {
            let source: Vec<_> = table.columns.iter().map(|c| c.heading()).collect();
            found.push(Heading {
                uri,
                table: table.display_name,
                id: table.id,
                area,
                header: header.is_some(),
                totals: if table.totals_row_count == Some(1) {
                    for column in &mut table.columns {
                        column.calculated_column_formula = None;
                        column.unique_name = None;
                    }
                    table.columns
                } else {
                    Vec::new()
                },
                keys: source.iter().map(|name| key(name)).collect(),
                names: source.clone(),
                source,
                used: Vec::new(),
            });
        }
    }
    found
}

impl Headings {
    #[inline(never)]
    fn on(&mut self, base: &Workbook, position: usize) -> &mut [Heading] {
        if self.0.len() <= position {
            self.0.resize_with(position + 1, || None);
        }
        self.0[position].get_or_insert_with(|| load(base, position))
    }

    /// A cell can already hold the requested content while its table still
    /// declares a different total. Keep that write until the part is fixed.
    pub(in super::super) fn unchanged(
        &mut self,
        base: &Workbook,
        position: usize,
        at: Address,
        cell: Option<&crate::Cell>,
        content: Option<&Content>,
        exact: bool,
    ) -> bool {
        // The result cache belongs to the existing formula. Retain it
        // when both the expression and the table agree with the request.
        if !exact
            && !matches!((content, cell), (Some(Content::Formula(f)), Some(crate::Cell::Formula(old))) if old.kind() == f.kind() && old.text() == f.text())
        {
            return false;
        }
        for h in self.on(base, position) {
            if at.row().get() + 1 != h.area.end().0 {
                continue;
            }
            let col = at.column().get();
            let Some(c) = col
                .checked_sub(h.area.start().column().get())
                .and_then(|i| h.totals.get(i as usize))
            else {
                continue;
            };
            let label = match cell {
                Some(crate::Cell::Formula(f)) => {
                    let first = h.area.start().row().get() + u32::from(h.header);
                    if c.totals_row_label.is_some() {
                        return false;
                    }
                    if c.totals_row_function == Some(crate::TotalsRowFunction::Custom) {
                        return c
                            .totals_row_formula
                            .as_ref()
                            .is_some_and(|t| t.text == f.text());
                    }
                    return c.totals_row_formula.is_none()
                        && !f
                            .text()
                            .as_bytes()
                            .windows(9)
                            .any(|w| w.eq_ignore_ascii_case(b"[[#Data],"))
                        && Rect::at(first, col, at.row().get(), col + 1).is_ok_and(|data| {
                            c.holds_total(cell, data, &base.inner.sheets[position].name, &h.table)
                        });
                },
                Some(crate::Cell::Value(Value::Text(t))) => {
                    Some(t.as_str()).filter(|s| !s.is_empty() && s.encode_utf16().count() <= 255)
                },
                Some(crate::Cell::Value(_)) => {
                    return c.totals_row_function == Some(crate::TotalsRowFunction::Custom)
                        && c.totals_row_formula.is_none()
                        && c.totals_row_label.is_none();
                },
                _ => None,
            };
            return c.totals_row_function.is_none()
                && c.totals_row_formula.is_none()
                && c.total_label().is_ok_and(|old| old.as_deref() == label);
        }
        exact
    }

    /// Check one heading before it is staged, given the headings that this
    /// edit has already changed. Returns whether this renames a
    /// heading; other cells are accepted.
    pub(super) fn check(
        &mut self,
        base: &Workbook,
        position: usize,
        at: Address,
        content: Option<&Content>,
    ) -> Result<bool> {
        for (n, heading) in self.on(base, position).iter_mut().enumerate() {
            if let Some(i) = heading.column(at) {
                let name = caption(content)?;
                let before = heading.names[i].clone();
                if name == before {
                    return Ok(false);
                }
                heading.rename(i, name);
                if let Err(error) = self.validate(base, position, n, i) {
                    self.on(base, position)[n].rename(i, before);
                    return Err(error);
                }
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// Check the changed name of one column against the other columns and
    /// the formulas.
    #[cold]
    fn validate(&mut self, base: &Workbook, position: usize, n: usize, i: usize) -> Result<()> {
        let heading = &self.on(base, position)[n];
        let name = &heading.keys[i];
        if heading
            .keys
            .iter()
            .enumerate()
            .any(|(other, key)| other != i && key == name)
        {
            return Err(refused(litchi_sheet::table_heading::DUPLICATE));
        }
        if *name == key(&heading.source[i]) {
            return Ok(());
        }
        if heading.used.is_empty() {
            self.read_formulas(base)?;
        }
        if self.on(base, position)[n].used[i] {
            return Err(refused(
                "a formula or a slicer uses this table column; change it before the heading",
            ));
        }
        Ok(())
    }

    /// Find the columns that formulas name, for all tables of the workbook
    /// at once. A later heading of this edit needs no second scan.
    #[cold]
    fn read_formulas(&mut self, base: &Workbook) -> Result<()> {
        let mut columns = ColumnUse::new();
        for position in 0..base.inner.sheets.len() {
            for heading in self.on(base, position) {
                columns.push(
                    heading.uri.as_str(),
                    heading.id,
                    position,
                    &heading.table,
                    heading.area,
                    &heading.source,
                );
            }
        }
        CatalogChange::column_dependency(&base.inner.package, &base.inner.defined_names, &columns)?;
        for (heading, used) in self
            .0
            .iter_mut()
            .flatten()
            .flatten()
            .zip(columns.into_used())
        {
            heading.used = used;
        }
        Ok(())
    }

    /// Store changed heading cells as text and rename their table columns.
    pub(super) fn lower(
        &mut self,
        base: &Workbook,
        sheets: &mut BTreeMap<usize, SheetActions>,
        parts: &mut Vec<PartChange>,
    ) -> Result<()> {
        for (&position, actions) in sheets {
            if actions.cells.is_empty() {
                continue;
            }
            for n in 0..self.on(base, position).len() {
                let heading = &mut self.on(base, position)[n];
                let mut changed = Vec::new();
                let width = if heading.header {
                    heading.names.len()
                } else {
                    0
                };
                for i in 0..width {
                    let start = heading.area.start();
                    let at = Address::at(start.row().get(), start.column().get() + i as u32)?;
                    // The earlier check of an item saw only the items before it.
                    let mut name = heading.source[i].clone();
                    if let Some(action) = actions.cells.get_mut(&at)
                        && let Some(staged) = staged(action)?
                    {
                        name = staged;
                    }
                    if name != heading.names[i] {
                        heading.rename(i, name);
                    }
                    if heading.names[i] != heading.source[i] {
                        changed.push(i);
                    }
                }
                for &i in &changed {
                    self.validate(base, position, n, i)?;
                }
                let heading = &self.on(base, position)[n];
                let row = heading.area.end().0 - 1;
                let left = heading.area.start().column().get();
                let totals = !heading.totals.is_empty()
                    && actions
                        .cells
                        .range(
                            Address::at(row, left)?..=Address::at(row, heading.area.end().1 - 1)?,
                        )
                        .any(|(_, action)| crate::workbook::edit::arrays::writes(action));
                if !changed.is_empty() || totals {
                    let before = base.inner.package.get_part(&heading.uri)?.blob_arc();
                    let mut after = if changed.is_empty() {
                        None
                    } else {
                        Some(heading.rewrite(&before)?)
                    };
                    if totals {
                        let xml = after.as_deref().unwrap_or(&before);
                        if let Some(updated) = crate::sheet::settings::sync_totals(
                            xml,
                            &base.inner.sheets[position].name,
                            &mut actions.cells,
                        )? {
                            after = Some(updated);
                        }
                    }
                    let Some(after) = after else { continue };
                    parts.push(PartChange {
                        after: Arc::new(after),
                        before,
                        uri: heading.uri.clone(),
                        before_source: None,
                        after_source: None,
                    });
                }
            }
        }
        Ok(())
    }
}

/// The part of a table whose columns take these names, or `None` when they
/// have them already or no header row shows them.
///
/// # Errors
///
/// Refuses equal names and a name that a formula uses.
#[cold]
pub(crate) fn renamed(
    base: &Workbook,
    position: usize,
    uri: &PackURI,
    names: &[(String, Option<crate::TotalsRowFunction>)],
) -> Result<Option<Vec<u8>>> {
    let mut headings = Headings::default();
    let tables = headings.on(base, position);
    let Some(n) = tables
        .iter()
        .position(|h| h.header && h.uri == *uri && h.names.len() == names.len())
    else {
        return Ok(None);
    };
    if tables[n]
        .names
        .iter()
        .zip(names)
        .all(|(old, (new, _))| old == new)
    {
        return Ok(None);
    }
    for (i, (name, _)) in names.iter().enumerate() {
        tables[n].rename(i, checked(name)?);
    }
    for i in 0..names.len() {
        headings.validate(base, position, n, i)?;
    }
    let xml = base.inner.package.get_part(uri)?.blob();
    headings.on(base, position)[n].rewrite(xml).map(Some)
}

impl Heading {
    fn column(&self, at: Address) -> Option<usize> {
        let start = self.area.start();
        let i = at.column().get().checked_sub(start.column().get())? as usize;
        (self.header && at.row() == start.row() && i < self.names.len()).then_some(i)
    }

    fn rename(&mut self, i: usize, name: String) {
        self.keys[i] = key(&name);
        self.names[i] = name;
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
                    let name = e
                        .unchecked_attributes()
                        .flatten()
                        .find(|a| a.key.as_ref() == b"name");
                    if let Some(old) = name {
                        // The value borrows the source part.
                        let start = old.value.as_ptr() as usize - xml.as_ptr() as usize;
                        debug_assert!(start < end);
                        output.extend_from_slice(&xml[copied..start]);
                        let name = encoded(&self.names[i]);
                        output.extend_from_slice(quick_xml::escape::escape(&name).as_bytes());
                        copied = start + old.value.len();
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
            return Err(formula());
        },
        None => "",
    };
    checked(text)
}

fn checked(text: &str) -> Result<String> {
    litchi_sheet::table_heading::check(text).map_err(refused)?;
    Ok(text.to_owned())
}

/// The heading that a staged change writes, or `None` when it keeps the
/// content. Other values than text are replaced by their text.
#[inline(never)]
fn staged(action: &mut Action) -> Result<Option<String>> {
    let Action::Update { payload, .. } = action else {
        return caption(None).map(Some);
    };
    let name = match payload {
        None | Some(Payload::Cache(_)) => return Ok(None),
        Some(Payload::SharedString { text, .. }) => return checked(text.as_str()).map(Some),
        Some(Payload::Rich(text)) => return checked(&text.text()).map(Some),
        Some(Payload::Set(content)) => caption(Some(content))?,
        Some(Payload::SharedFormula { .. }) => return Err(formula()),
        Some(_) => caption(None)?,
    };
    if !matches!(payload, Some(Payload::Set(Content::Value(Value::Text(_))))) {
        *payload = Some(Payload::Set(Content::Value(Value::text(name.as_str()))));
    }
    Ok(Some(name))
}
