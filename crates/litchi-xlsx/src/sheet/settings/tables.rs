//! Worksheet table ownership and its cell and package changes.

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
    /// The whole range, including any heading and totals rows.
    pub range: Rect,
    /// Whether the first row holds the headings.
    pub header: bool,
    /// Whether the last row holds the totals.
    pub total: bool,
    /// The headings and total functions in column order. Blank and repeated
    /// headings are completed as Excel completes them.
    pub columns: Vec<(String, Option<Function>)>,
    /// The style name and its options.
    pub style: TableStyleInfo,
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
        for (kind, max) in [("Light", 21), ("Medium", 28), ("Dark", 11)] {
            if let Some(number) = name.get(kind.len()..)
                && name[..kind.len()].eq_ignore_ascii_case(kind)
                && let Ok(n @ 1..) = number.parse::<u8>()
                && n <= max
            {
                return Some(format!("TableStyle{kind}{n}"));
            }
        }
        None
    }

    /// Whether the name is a valid Excel table identifier, independent of other declarations.
    #[must_use]
    pub fn valid_name(&self) -> bool {
        super::table_name::valid(&self.name)
    }
}

/// Complete blank and repeated headings without taking a later heading's text.
#[cold]
fn complete_columns(columns: &mut [(String, Option<Function>)]) -> Result<()> {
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
            return Err(invalid("use table headings of at most 255 characters"));
        }
    }
    Ok(())
}

/// The XML of a new table part.
#[cold]
fn markup(table: &NewTable, id: u32, strict: bool, totals: &[Option<String>]) -> Result<Vec<u8>> {
    use quick_xml::escape::escape;
    use std::fmt::Write as _;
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
        write!(xml, r#"<autoFilter ref="{filter}"/>"#).map_err(malformed)?;
    }
    write!(xml, r#"<tableColumns count="{}">"#, table.columns.len()).map_err(malformed)?;
    for (i, (name, function)) in table.columns.iter().enumerate() {
        let name = crate::workbook::edit::encoded_heading(name);
        write!(
            xml,
            r#"<tableColumn id="{}" name="{}""#,
            i + 1,
            escape(&name)
        )
        .map_err(malformed)?;
        if let Some(function) = function {
            write!(xml, r#" totalsRowFunction="{}""#, function.as_str()).map_err(malformed)?;
        }
        if let Some(Some(formula)) = totals.get(i) {
            write!(xml, "><totalsRowFormula>{}", escape(formula)).map_err(malformed)?;
            xml += "</totalsRowFormula></tableColumn>";
        } else {
            xml += "/>";
        }
    }
    xml += "</tableColumns><tableStyleInfo";
    if let Some(style) = &table.style.name {
        write!(xml, r#" name="{}""#, escape(style)).map_err(malformed)?;
    }
    for (option, value) in [
        ("showFirstColumn", table.style.show_first_column),
        ("showLastColumn", table.style.show_last_column),
        ("showRowStripes", table.style.show_row_stripes),
        ("showColumnStripes", table.style.show_column_stripes),
    ] {
        if let Some(value) = value {
            write!(xml, r#" {option}="{}""#, u8::from(value)).map_err(malformed)?;
        }
    }
    xml += "/></table>";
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

impl Package {
    /// Create a worksheet table, assigning its identifiers and completing blank
    /// and duplicate headings. The supplied range includes any totals row.
    /// Returns the new table's zero-based position and the reversible edit.
    ///
    /// # Errors
    /// Refuses conflicts with worksheet objects, protected sheets, invalid
    /// declarations, unsafe cell replacements and edits beyond the given limits.
    #[cold]
    pub fn create_table(
        &self,
        sheet: usize,
        mut table: NewTable,
        options: EditOptions,
    ) -> Result<(usize, Commit)> {
        let mut edit = self.edit_worksheet_settings(options)?;
        let area = table.range;
        let uri = edit.staged.worksheet(sheet)?;
        editable(edit.staged.blob(&uri)?)?;
        let target = edit.staged.free_name("/xl/tables/table", ".xml")?;
        edit.check_table_area(sheet, &target, None, area)?;
        let id = identity(self, &mut table)?;
        let header = u32::from(table.header);
        let total = u32::from(table.total);
        if area.rows() < header + total || area.rows() <= total {
            return Err(invalid("the range must fit the header and totals rows"));
        }
        if table.columns.len() != area.columns() as usize {
            return Err(invalid("table width does not match its columns"));
        }
        let end = area.end().0;
        let first = area.start().row().get();
        let left = area.start().column().get();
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
                match grid.cell(at)?.stored() {
                    // Rich text that already matches keeps its runs.
                    Some(crate::Cell::Value(crate::Value::Text(text))) if text.as_str() == name => {
                    },
                    Some(crate::Cell::Formula(formula)) if formula.cached().is_none() => {
                        return Err(Error::Unsupported {
                            feature: "a table heading with a formula that has no stored result",
                        });
                    },
                    _ => {
                        ws.set(at, name.as_str())?;
                    },
                }
            }
            let code = match function {
                Some(function) if table.total => match function {
                    Function::Average => 101,
                    Function::CountNums => 102,
                    Function::Count => 103,
                    Function::Max => 104,
                    Function::Min => 105,
                    Function::StdDev => 107,
                    Function::Sum => 109,
                    Function::Var => 110,
                    Function::Custom => 0,
                },
                _ => continue,
            };
            let at = Address::at(end - 1, col)?;
            if code == 0 {
                let Some(crate::Cell::Formula(formula)) = grid.cell(at)?.stored() else {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "table_total",
                        "a custom total needs a formula in its totals cell",
                    ));
                };
                totals.resize(i, None);
                totals.push(Some(formula.text().to_owned()));
            } else {
                let range = Rect::at(first + header, col, end - 1, col + 1)?;
                let formula = format!("SUBTOTAL({code},{})", range.a1());
                ws.set(at, crate::Content::Formula(Formula::new(formula)?))?;
            }
        }
        let cells = cells.commit()?.into_package();
        let layout = WorksheetLayout::for_settings(cells.opc().get_part(&uri)?.blob())?;
        let data = markup(&table, id, layout.strict, &totals)?;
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
        Ok((index, edit.commit()?))
    }
}

impl Edit {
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
    let Some(child) = layout.child("tableParts") else {
        let at = layout.insertion("tableParts");
        let body = format!(r#"<{prefix}tableParts count="{count}">{item}</{prefix}tableParts>"#);
        return Ok(splice(xml, at..at, body.as_bytes()));
    };
    let body = &xml[child.span.clone()];
    // The layout already delimits the entire container, including its close.
    let edited = if body.ends_with(b"/>") {
        let stop = body
            .iter()
            .position(|b| b.is_ascii_whitespace() || *b == b'/')
            .ok_or_else(|| invalid("missing tableParts name"))?;
        let name = std::str::from_utf8(&body[1..stop]).map_err(malformed)?;
        let tail = format!(">{item}</{name}>");
        splice(body, body.len() - 2..body.len(), tail.as_bytes())
    } else {
        let close =
            memchr::memrchr(b'<', body).ok_or_else(|| invalid("missing tableParts close"))?;
        splice(body, close..close, item.as_bytes())
    };
    let edited = attrs(&edited, &[("count", Some(count.to_string()))])?;
    Ok(splice(xml, child.span.clone(), &edited))
}
