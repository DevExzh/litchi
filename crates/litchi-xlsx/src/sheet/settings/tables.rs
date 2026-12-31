//! Worksheet table ownership and its cell and package changes.

pub(super) mod totals;

use super::{
    Commit, Edit, Event, Rect, Result, WorksheetLayout, attrs, invalid, malformed, splice,
};
use crate::part_edit::{exclusively_owned, remove_unreferenced};
use crate::sheet::key;
use crate::workbook::worksheet::related_names;
use crate::{
    Address, EditOptions, Error, Formula, Package, Table, TableStyleInfo,
    TotalsRowFunction as Function,
};
use litchi_core::edit::RefusalKind;
use litchi_opc::BlobPart;
use litchi_opc::constants::{content_type::SML_TABLE, relationship_type as rt};
use std::collections::HashMap;

/// A table to create over existing worksheet cells.
#[derive(Debug, Clone)]
pub struct NewTable {
    /// The table name, or an empty string for the next free `TableN`.
    pub name: String,
    /// The range of any heading row and the data rows. A totals row is added
    /// below it.
    pub range: Rect,
    /// Whether the first row holds the headings.
    pub header: bool,
    /// Whether the table gets a totals row.
    pub total: bool,
    /// Whether the row below the range may already hold these totals. Each
    /// column with a function then needs a cell with that total, and the
    /// row keeps its cells. Otherwise the row must be empty.
    pub reuse_total: bool,
    /// The headings and total functions in column order. Blank and repeated
    /// headings are completed as Excel completes them.
    pub columns: Vec<(String, Option<Function>)>,
    /// The style name and its options.
    pub style: TableStyleInfo,
}

#[cold]
fn total_refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "table_total_row", reason)
}

/// The first argument of `SUBTOTAL` for a total, or zero for a custom formula.
fn subtotal(function: Function) -> u8 {
    match function {
        Function::Average => 101,
        Function::CountNums => 102,
        Function::Count => 103,
        Function::Max => 104,
        Function::Min => 105,
        Function::StdDev => 107,
        Function::Sum => 109,
        Function::Var => 110,
        Function::Custom => 0,
    }
}

/// Whether a cell already holds the total of a table column.
#[must_use]
pub fn holds_total(cell: Option<&crate::Cell>, function: Function) -> bool {
    let Some(crate::Cell::Formula(formula)) = cell else {
        return false;
    };
    let code = subtotal(function);
    code == 0
        || formula
            .text()
            .to_ascii_uppercase()
            .strip_prefix("SUBTOTAL(")
            .and_then(|rest| rest.split_once(','))
            .is_some_and(|(first, _)| first.trim().parse() == Ok(code))
}

#[cold]
fn identity(package: &Package, table: &mut NewTable) -> Result<u32> {
    let (used, highest) = super::table_name::taken_names(package.opc(), None)?;
    let id = highest
        .checked_add(1)
        .ok_or_else(|| invalid("table ID overflow"))?;
    if table.name.is_empty() {
        table.name = (id..=u32::MAX)
            .map(|n| format!("Table{n}"))
            .find(|n| !used.contains(&key(n)))
            .ok_or_else(|| invalid("no free table name"))?;
    } else if !super::table_name::valid(&table.name) || used.contains(&key(&table.name)) {
        return Err(Error::refused(
            RefusalKind::UnsupportedProperty,
            "table_name",
            "use a unique Excel table name that is not a cell reference or defined name",
        ));
    }
    Ok(id)
}

#[cold]
fn table_style(edit: &Edit, name: &str) -> Result<Option<String>> {
    if name.eq_ignore_ascii_case("none") {
        return Ok(None);
    }
    if let Some(builtin) = Table::builtin_style(name) {
        return Ok(Some(builtin));
    }
    if let Some(styles) = edit.staged.styles() {
        let mut reader = quick_xml::Reader::from_reader(edit.staged.blob(&styles)?);
        loop {
            match reader.read_event().map_err(malformed)? {
                Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"tableStyle" => {
                    if let Some(custom) = litchi_ooxml_common::xml::unqualified_attribute_value(
                        &e,
                        b"name",
                        reader.decoder(),
                    )? && crate::sheet::equivalent(name, &custom)
                    {
                        return Ok(Some(custom));
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
    }
    let kind = if name.starts_with('{') && name.ends_with('}') {
        RefusalKind::UnsupportedProperty
    } else {
        RefusalKind::InvalidValue
    };
    Err(Error::refused(
        kind,
        "table_style",
        "use a built-in table style or a style defined in this workbook",
    ))
}

impl Table {
    /// Canonical built-in table style name for a full or abbreviated style.
    #[must_use]
    #[cold]
    pub fn builtin_style(text: &str) -> Option<String> {
        let text = text.to_ascii_lowercase();
        let name = text.strip_prefix("tablestyle").unwrap_or(&text);
        let (kind, number) = name.split_at(name.find(|c: char| c.is_ascii_digit())?);
        let (kind, max) = match kind {
            "light" => ("Light", 21),
            "medium" => ("Medium", 28),
            "dark" => ("Dark", 11),
            _ => return None,
        };
        let number = number.parse::<u8>().ok()?;
        (1..=max)
            .contains(&number)
            .then(|| format!("TableStyle{kind}{number}"))
    }

    /// Whether the name is a valid Excel table identifier, independent of other declarations.
    #[must_use]
    pub fn valid_name(&self) -> bool {
        super::table_name::valid(&self.name)
    }
}

/// Complete blank and repeated headings without taking a later heading's text.
///
/// # Errors
/// Refuses a heading of more than 255 characters.
#[doc(hidden)]
#[cold]
pub fn complete_columns(columns: &mut [(String, Option<Function>)]) -> Result<()> {
    // The next suffix of a heading, or zero before its first column.
    let mut suffixes: HashMap<String, usize> = HashMap::new();
    for (name, _) in &*columns {
        suffixes.insert(key(name).into(), 0);
    }
    for (i, (name, _)) in columns.iter_mut().enumerate() {
        let folded = String::from(key(name));
        let blank = name.is_empty();
        let next = suffixes.get(&folded).copied().unwrap_or(0);
        if next == 0 && !blank {
            suffixes.insert(folded, 2);
        } else {
            let base = if blank { "Column" } else { name.as_str() };
            let mut suffix = if next == 0 { i + 1 } else { next };
            let (text, new) = loop {
                let text = format!("{base}{suffix}");
                suffix += 1;
                let new = String::from(key(&text));
                if !suffixes.contains_key(&new) {
                    break (text, new);
                }
            };
            suffixes.insert(new, 2);
            suffixes.insert(folded, suffix);
            *name = text;
        }
        if name.encode_utf16().count() > 255 {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "table_columns",
                "use table headings of at most 255 characters",
            ));
        }
    }
    Ok(())
}

/// The XML of a new table part.
#[cold]
fn markup(
    table: &NewTable,
    id: u32,
    strict: bool,
    totals: &[Option<String>],
    labels: &[String],
) -> Result<Vec<u8>> {
    use quick_xml::escape::escape;
    let namespace = if strict {
        "http://purl.oclc.org/ooxml/spreadsheetml/main"
    } else {
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    };
    let name = escape(&table.name);
    let mut xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="{namespace}" id="{id}" name="{name}" displayName="{name}" ref="{}""#,
        table.range.a1()
    );
    if !table.header {
        xml += r#" headerRowCount="0""#;
    }
    xml += if table.total {
        r#" totalsRowCount="1">"#
    } else {
        r#" totalsRowShown="0">"#
    };
    if table.header {
        let (end, right) = table.range.end();
        let filter = Rect::new(table.range.start(), end - u32::from(table.total), right)?.a1();
        xml += &format!(r#"<autoFilter ref="{filter}"/>"#);
    }
    xml += &format!(r#"<tableColumns count="{}">"#, table.columns.len());
    for (i, (name, function)) in table.columns.iter().enumerate() {
        let name = crate::workbook::edit::encoded_heading(name);
        xml += &format!(r#"<tableColumn id="{}" name="{}""#, i + 1, escape(&name));
        if let Some(function) = function {
            xml += &format!(r#" totalsRowFunction="{}""#, function.as_str());
        }
        if let Some(label) = labels.get(i).filter(|s| !s.is_empty()) {
            let label = crate::workbook::edit::encoded_heading(label);
            xml += &format!(r#" totalsRowLabel="{}""#, escape(&label));
        }
        if let Some(Some(formula)) = totals.get(i) {
            xml += &format!("><totalsRowFormula>{}", escape(formula));
            xml += "</totalsRowFormula></tableColumn>";
        } else {
            xml += "/>";
        }
    }
    xml += "</tableColumns></table>";
    crate::parse_table_xml(xml.as_bytes())?.ok_or_else(|| invalid("invalid new table"))?;
    Ok(xml.into_bytes())
}

fn editable(xml: &[u8]) -> Result<()> {
    if crate::sheet_protection::parse_protection(xml)?
        .sheet_protection()
        .is_some_and(|p| p.sheet_locked())
    {
        return Err(Error::Unsupported {
            feature: "changing tables on a protected worksheet",
        });
    }
    Ok(())
}

/// Make a cell hold the name of its column; tells whether it did not before.
#[cold]
fn write_heading(
    grid: &crate::Worksheet,
    target: &mut crate::workbook::edit::Sheet<'_>,
    at: Address,
    name: &str,
) -> Result<bool> {
    match grid.cell(at)?.stored() {
        // Rich text that already matches keeps its runs.
        Some(crate::Cell::Value(crate::Value::Text(text))) if text.as_str() == name => {
            return Ok(false);
        },
        Some(crate::Cell::Formula(formula)) if formula.cached().is_none() => {
            return Err(Error::Unsupported {
                feature: "a table heading with a formula that has no stored result",
            });
        },
        _ => {},
    }
    target.set(at, crate::Content::from(name))?;
    Ok(true)
}

impl Package {
    /// Create a worksheet table, assigning its identifiers and completing blank
    /// and duplicate headings. A totals row is added below the supplied range.
    /// Returns the new table's zero-based position and the reversible edit.
    ///
    /// # Errors
    /// Refuses conflicts with worksheet objects, protected sheets, invalid
    /// declarations, unsafe cell replacements and edits beyond the given limits.
    #[cold]
    pub fn create_table(
        &self,
        sheet: usize,
        table: NewTable,
        options: EditOptions,
    ) -> Result<(usize, Commit)> {
        self.create_table_with_labels(sheet, table, &[], options)
    }

    /// Create a table with totals labels in column order.
    ///
    /// # Errors
    /// As for [`Self::create_table`]. Labels also require a totals row and
    /// may not share cells with functions or overwrite existing data.
    #[doc(hidden)]
    #[cold]
    pub fn create_table_with_labels(
        &self,
        sheet: usize,
        mut table: NewTable,
        labels: &[String],
        options: EditOptions,
    ) -> Result<(usize, Commit)> {
        let mut edit = self.edit_worksheet_settings(options)?;
        let data = table.range;
        let uri = edit.staged.worksheet(sheet)?;
        editable(edit.staged.blob(&uri)?)?;
        let target = edit.staged.free_name("/xl/tables/table", ".xml")?;
        edit.check_table_area(sheet, &target, None, data)?;
        let id = identity(self, &mut table)?;
        let header = u32::from(table.header);
        if data.rows() <= header {
            return Err(invalid(
                "the range must hold a data row below the heading row",
            ));
        }
        if table.columns.len() != data.columns() as usize {
            return Err(invalid("table width does not match its columns"));
        }
        if labels.len() > table.columns.len() || (!labels.is_empty() && !table.total) {
            return Err(total_refused("labels require a column in the totals row"));
        }
        let end = data.end().0;
        let first = data.start().row().get();
        let left = data.start().column().get();
        let mut occupied = false;
        if table.total {
            (table.range, occupied) =
                edit.add_total_row(sheet, &target, data, table.reuse_total)?;
        }
        if let Some(name) = &table.style.name {
            table.style.name = table_style(&edit, name)?;
        }
        complete_columns(&mut table.columns)?;
        let grid = self
            .workbook_ref()
            .sheet(sheet)?
            .ok_or_else(|| invalid("missing sheet"))?;
        let mut totals = Vec::new();
        let mut cells = self.edit_with_options(options)?;
        let mut ws = cells
            .sheet(sheet)?
            .ok_or_else(|| invalid("missing table worksheet"))?;
        for (i, (name, function)) in table.columns.iter().enumerate() {
            let col = left + i as u32;
            if table.header {
                let at = Address::at(first, col)?;
                write_heading(&grid, &mut ws, at, name)?;
            }
            if let Some(label) = labels.get(i).filter(|s| !s.is_empty()) {
                let at = Address::at(end, col)?;
                let cell = grid.cell(at)?;
                if function.is_some()
                    || !matches!(cell.stored(), None | Some(crate::Cell::Empty))
                        && !matches!(cell.stored(), Some(crate::Cell::Value(crate::Value::Text(t))) if t.as_str() == label)
                {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "table_label",
                        "a total label needs a free cell",
                    ));
                }
                write_heading(&grid, &mut ws, at, label)?;
            }
            let Some(function) = function.filter(|_| table.total) else {
                continue;
            };
            let code = subtotal(function);
            let at = Address::at(end, col)?;
            let total = grid.cell(at)?;
            if code == 0 {
                if matches!(total.stored(), Some(crate::Cell::Value(v)) if !matches!(v, crate::Value::Text(_)))
                {
                    continue;
                }
                let Some(crate::Cell::Formula(formula)) = total.stored() else {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "table_total",
                        "a custom total needs a formula in its totals cell",
                    ));
                };
                totals.resize(i, None);
                totals.push(Some(formula.text().to_owned()));
            } else if occupied {
                let data = Rect::at(first + header, col, end, col + 1)?;
                let occupied_total = || {
                    total_refused(
                        "the row below the table is occupied and does not hold these totals",
                    )
                };
                let Some(crate::Cell::Formula(formula)) = total.stored() else {
                    return Err(occupied_total());
                };
                if !totals::matches_subtotal(
                    formula.text(),
                    function,
                    data,
                    grid.name(),
                    &table.name,
                    name,
                ) {
                    return Err(occupied_total());
                }
                if let Some(text) = totals::implicit_data(formula.text()) {
                    ws.set(at, crate::Content::Formula(Formula::new(text)?))?;
                }
            } else {
                let range = Rect::at(first + header, col, end, col + 1)?;
                let formula = format!("SUBTOTAL({code},{})", range.a1());
                ws.set(at, crate::Content::Formula(Formula::new(formula)?))?;
            }
        }
        let cells = cells.commit()?.into_package();
        let layout = WorksheetLayout::for_settings(cells.opc().get_part(&uri)?.blob())?;
        let data = markup(&table, id, layout.strict, &totals, labels)?;
        let mut index = 0;
        edit.staged.update_all(&mut |opc| {
            *opc = cells.opc().clone();
            opc.add_part(Box::new(BlobPart::new(
                target.clone(),
                SML_TABLE.to_owned(),
                data.clone(),
            )));
            let part = opc.get_part_mut(&uri)?;
            let id = part.relate_to(
                &target.relative_ref(uri.base_uri()),
                if layout.strict {
                    rt::STRICT_TABLE
                } else {
                    rt::TABLE
                },
            );
            let names = related_names(part.rels(), &[rt::TABLE, rt::STRICT_TABLE])?;
            index = names
                .iter()
                .position(|n| n == &target)
                .ok_or_else(|| invalid("missing table relationship"))?;
            let output = table_parts(part.blob(), &layout, &id, names.len())?;
            part.set_blob(output);
            Ok(())
        })?;
        edit.set_table_style(sheet, index, &table.style)?;
        Ok((index, edit.commit()?))
    }
}

impl Package {
    /// Name the columns of a table with a visible header row, by its
    /// zero-based worksheet and table positions, and write the names into the
    /// header cells from `start` on. Returns the package, the bytes its undo
    /// keeps and whether anything changed.
    ///
    /// # Errors
    /// Refuses empty and equal names and a column that a formula uses.
    #[doc(hidden)]
    #[cold]
    pub fn name_table_columns(
        &self,
        (sheet, table): (usize, usize),
        start: Address,
        names: &[(String, Option<Function>)],
        options: impl Fn() -> EditOptions,
    ) -> Result<(Package, usize, bool)> {
        let mut edit = self.edit_worksheet_settings(options())?;
        let uri = edit.table_uri(sheet, table)?;
        let part = crate::workbook::edit::rename_headings(self.workbook_ref(), sheet, &uri, names)?;
        let mut changed = part.is_some();
        if let Some(part) = part {
            edit.staged.replace_blob(&uri, part)?;
        }
        let named = edit.commit()?;
        let mut size = named.patch().retained_bytes();
        let mut package = named.into_package();
        let missing = || invalid("missing table worksheet");
        let grid = self.workbook_ref().sheet(sheet)?.ok_or_else(missing)?;
        let mut cells = package.edit_with_options(options())?;
        let mut target = cells.sheet(sheet)?.ok_or_else(missing)?;
        let mut written = false;
        for (column, (name, _)) in (start.column().get()..).zip(names) {
            let at = Address::at(start.row().get(), column)?;
            written |= write_heading(&grid, &mut target, at, name)?;
        }
        if written {
            let cells = cells.commit()?;
            size = size.saturating_add(cells.patch().retained_bytes());
            package = cells.into_package();
            changed = true;
        }
        Ok((package, size, changed))
    }
}

impl Edit {
    /// The range of a table with a totals row below its other rows, and
    /// whether that row is occupied. `reuse` accepts an occupied row.
    #[cold]
    pub(super) fn add_total_row(
        &self,
        sheet: usize,
        table: &litchi_opc::PackURI,
        data: Rect,
        reuse: bool,
    ) -> Result<(Rect, bool)> {
        let (end, right) = data.end();
        let row = Rect::at(end, data.start().column().get(), end + 1, right)
            .map_err(|_| total_refused("the table ends at the last worksheet row"))?;
        let grown = Rect::new(data.start(), end + 1, right)?;
        let xml = self.staged.blob(&self.staged.worksheet(sheet)?)?;
        let occupied = crate::workbook::cell_search::occupied(xml, row)?;
        if occupied && !reuse {
            return Err(total_refused("the row below the table is occupied"));
        }
        self.check_table_area(sheet, table, Some(data), grown)
            .map_err(|error| match error {
                Error::Unsupported { feature } => total_refused(feature),
                error => error,
            })?;
        Ok((grown, occupied))
    }

    /// Remove one independently owned table, leaving the worksheet cells intact.
    ///
    /// # Errors
    /// Refuses protected sheets and tables with dependent formulas or parts.
    #[cold]
    pub fn remove_table(&mut self, sheet: usize, index: usize) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let target = self.table_uri(sheet, index)?;
        let opc = self.staged.opc();
        let xml = self.staged.blob(&uri)?;
        editable(xml)?;
        let table = crate::parse_table_xml(self.staged.blob(&target)?)?
            .ok_or_else(|| invalid("missing table"))?;
        let catalog =
            crate::raw::parse_catalog(opc.main_document_part()?.blob(), &opc.read_limits())?;
        if !exclusively_owned(opc, [&target])?
            || !opc.get_part(&target)?.rels().is_empty()
            || crate::workbook::name_use::CatalogChange::table_dependency(
                opc,
                &catalog.defined_names,
                &[&table.name, &table.display_name],
            )?
            .is_some()
        {
            return Err(Error::Unsupported {
                feature: "removing a table that a formula or another part uses",
            });
        }
        let rels = opc.get_part(&uri)?.rels();
        let id = rels
            .iter()
            .find(|r| r.target_partname().is_ok_and(|part| part == target))
            .ok_or_else(|| invalid("missing table relationship"))?
            .r_id()
            .to_owned();
        let count = related_names(rels, &[rt::TABLE, rt::STRICT_TABLE])?.len() - 1;
        let after = without_table_part(xml, &id, count)?;
        self.staged.update_all(&mut |opc| {
            let part = opc.get_part_mut(&uri)?;
            part.set_blob(after.clone());
            part.rels_mut().remove(&id);
            remove_unreferenced(opc, &target);
            Ok(())
        })
    }
}

/// Drop the reference with the relationship `id` from the `count` others.
#[cold]
fn without_table_part(xml: &[u8], id: &str, count: usize) -> Result<Vec<u8>> {
    let missing = || invalid("missing worksheet table reference");
    let layout = WorksheetLayout::for_settings(xml)?;
    let span = layout.child("tableParts").ok_or_else(missing)?.span.clone();
    if count == 0 {
        return Ok(splice(xml, span, &[]));
    }
    let body = &xml[span.clone()];
    let close = |at: usize| memchr::memchr(b'>', &body[at..]).map(|i| at + i + 1);
    let at = memchr::memmem::find(body, format!("\"{id}\"").as_bytes())
        .or_else(|| memchr::memmem::find(body, format!("'{id}'").as_bytes()))
        .ok_or_else(missing)?;
    let start = memchr::memrchr(b'<', &body[..at]).ok_or_else(missing)?;
    let mut end = close(at).ok_or_else(missing)?;
    if body[end - 2] != b'/' {
        end = close(end).ok_or_else(missing)?;
    }
    let body = attrs(
        &splice(body, start..end, &[]),
        &[("count", Some(count.to_string()))],
    )?;
    Ok(splice(xml, span, &body))
}

#[cold]
fn table_parts(xml: &[u8], layout: &WorksheetLayout, id: &str, count: usize) -> Result<Vec<u8>> {
    let prefix = &layout.prefix;
    let ns = layout.relationship_namespace();
    let item = format!(r#"<{prefix}tablePart xmlns:r="{ns}" r:id="{id}"/>"#);
    let span = match layout.child("tableParts") {
        Some(child) if !xml[child.span.clone()].ends_with(b"/>") => child.span.clone(),
        other => {
            let span = other.map_or_else(
                || {
                    let at = layout.insertion("tableParts");
                    at..at
                },
                |child| child.span.clone(),
            );
            let body =
                format!(r#"<{prefix}tableParts count="{count}">{item}</{prefix}tableParts>"#);
            return Ok(splice(xml, span, body.as_bytes()));
        },
    };
    let body = &xml[span.clone()];
    let close = memchr::memrchr(b'<', body).ok_or_else(|| invalid("missing tableParts close"))?;
    let edited = attrs(
        &splice(body, close..close, item.as_bytes()),
        &[("count", Some(count.to_string()))],
    )?;
    Ok(splice(xml, span, &edited))
}
