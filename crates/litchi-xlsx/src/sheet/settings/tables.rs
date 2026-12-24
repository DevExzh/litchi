//! Worksheet table ownership and its cell and package changes.

use super::{
    Commit, Edit, Event, Rect, Result, WorksheetLayout, attrs, invalid, malformed, splice,
};
use crate::part_edit::{exclusively_owned, remove_unreferenced};
use crate::sheet::key;
use crate::workbook::worksheet::related_names;
use crate::{Address, EditOptions, Error, Formula, Package, Table, TotalsRowFunction as Function};
use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::BlobPart;
use litchi_opc::constants::{content_type::SML_TABLE, relationship_type as rt};
use std::collections::{HashMap, HashSet};

#[cold]
fn identity(package: &Package, table: &mut Table) -> Result<()> {
    let mut used = HashSet::new();
    for n in package.workbook_ref().defined_names() {
        used.insert(key(&n.name));
    }
    let mut highest = 0;
    let package = package.opc();
    for part in package
        .iter_parts()
        .filter(|p| p.content_type() == SML_TABLE)
    {
        let other = crate::parse_table_xml(package.get_part(part.partname())?.blob())?
            .ok_or_else(|| invalid("missing table"))?;
        highest = highest.max(other.id);
        used.insert(key(&other.name));
        used.insert(key(&other.display_name));
    }
    table.id = highest
        .checked_add(1)
        .ok_or_else(|| invalid("table ID overflow"))?;
    if table.name.is_empty() {
        table.name = (table.id..=u32::MAX)
            .map(|n| format!("Table{n}"))
            .find(|n| !used.contains(&key(n)))
            .ok_or_else(|| invalid("no free table name"))?;
    } else if !table.valid_name() || used.contains(&key(&table.name)) {
        return Err(Error::refused(
            RefusalKind::UnsupportedProperty,
            "table_name",
            "use a unique Excel table name that is not a cell reference or defined name",
        ));
    }
    table.display_name.clone_from(&table.name);
    Ok(())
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

#[cold]
fn complete_columns(table: &mut Table) -> Result<()> {
    // A completed heading must not take the text of a later one.
    let mut taken: HashSet<_> = table.columns.iter().map(|c| key(&c.name)).collect();
    let mut first = HashSet::new();
    let mut next = HashMap::new();
    for (i, column) in table.columns.iter_mut().enumerate() {
        column.id = i as u32 + 1;
        let blank = column.name.is_empty();
        if blank || !first.insert(key(&column.name)) {
            let base = if blank { "Column" } else { &column.name };
            let suffix = next
                .entry(key(base))
                .or_insert(if blank { column.id } else { 2 });
            column.name = loop {
                let candidate = format!("{base}{suffix}");
                *suffix += 1;
                if taken.insert(key(&candidate)) {
                    break candidate;
                }
            };
        }
        if column.name.encode_utf16().count() > 255 {
            return Err(invalid("use table headings of at most 255 characters"));
        }
    }
    Ok(())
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
        mut table: Table,
        options: EditOptions,
    ) -> Result<(usize, Commit)> {
        let mut edit = self.edit_worksheet_settings(options)?;
        let area = table.range()?;
        let uri = edit.staged.worksheet(sheet)?;
        editable(edit.staged.blob(&uri)?)?;
        let target = edit.staged.free_name("/xl/tables/table", ".xml")?;
        edit.check_table_area(sheet, &target, None, area)?;
        identity(self, &mut table)?;
        let header = table.header_row_count.unwrap_or(1);
        let total = table.totals_row_count.unwrap_or(0);
        if header > 1 || total > 1 || area.rows() < header + total || area.rows() <= total {
            return Err(invalid("the range must fit the header and totals rows"));
        }
        let (end, right) = area.end();
        let first = area.start().row().get();
        let left = area.start().column().get();
        table.auto_filter_range = if header == 1 {
            Some(Rect::new(area.start(), end - total, right)?.a1())
        } else {
            None
        };
        if let Some(style) = &mut table.style_info
            && let Some(name) = &style.name
        {
            style.name = table_style(&edit, name)?;
        }
        complete_columns(&mut table)?;
        let grid = self
            .workbook_ref()
            .sheet(sheet)?
            .ok_or_else(|| invalid("missing sheet"))?;
        for (i, column) in table.columns.iter_mut().enumerate() {
            if column.totals_row_function == Some(Function::Custom) {
                let at = Address::at(end - 1, left + i as u32)?;
                let Some(crate::Cell::Formula(formula)) = grid.cell(at)?.stored() else {
                    return Err(Error::refused(
                        RefusalKind::UnsupportedProperty,
                        "table_total",
                        "a custom total needs a formula in its totals cell",
                    ));
                };
                column.totals_row_formula = Some(crate::TableFormula {
                    text: formula.text().into(),
                    array: None,
                });
            }
        }
        if table.sort_state.is_some() {
            return Err(invalid("a new worksheet table must be unsorted"));
        }

        if table.columns.len() != area.columns() as usize {
            return Err(invalid("table width does not match its columns"));
        }
        let mut cells = self.edit_with_options(options)?;
        let mut headings = Vec::new();
        {
            let mut ws = cells
                .sheet(sheet)?
                .ok_or_else(|| invalid("missing table worksheet"))?;
            for (i, column) in table.columns.iter().enumerate() {
                let col = left + i as u32;
                if header == 1 {
                    let at = Address::at(first, col)?;
                    match grid.cell(at)?.stored() {
                        // Rich text that already matches keeps its runs.
                        Some(crate::Cell::Value(crate::Value::Text(text)))
                            if text.as_str() == column.name =>
                        {
                            continue;
                        },
                        Some(crate::Cell::Formula(formula)) if formula.cached().is_none() => {
                            return Err(Error::Unsupported {
                                feature: "a table heading with a formula that has no stored result",
                            });
                        },
                        _ => {},
                    }
                    if ws.set_coalesced(at, crate::Content::from(column.name.as_str()))?
                        && column.name.trim() == column.name
                    {
                        headings.push(at.a1());
                    }
                }
                if total == 1
                    && let Some(function) = column.totals_row_function
                {
                    let code = match function {
                        Function::Average => 101,
                        Function::CountNums => 102,
                        Function::Count => 103,
                        Function::Max => 104,
                        Function::Min => 105,
                        Function::StdDev => 107,
                        Function::Sum => 109,
                        Function::Var => 110,
                        Function::Custom => continue,
                    };
                    let range = Rect::at(first + header, col, end - 1, col + 1)?;
                    ws.set_coalesced(
                        Address::at(end - 1, col)?,
                        crate::Content::Formula(Formula::new(format!(
                            "SUBTOTAL({code},{})",
                            range.a1()
                        ))?),
                    )?;
                }
            }
        }
        let cells = cells.commit()?.into_package();
        let layout = WorksheetLayout::for_settings(cells.opc().get_part(&uri)?.blob())?;
        for column in &mut table.columns {
            column.name = crate::workbook::edit::encoded_heading(&column.name);
        }
        let data = crate::table::write_in(&table, layout.strict, None)?;
        let index = edit.staged.update(|opc| {
            *opc = cells.opc().clone();
            opc.add_part(Box::new(BlobPart::new(
                target.clone(),
                SML_TABLE.to_owned(),
                data,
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
            let index = names
                .iter()
                .position(|n| n == &target)
                .ok_or_else(|| invalid("missing table relationship"))?;
            let mut output = table_parts(part.blob(), &layout, &id, names.len())?;
            plain_headings(&mut output, &layout, &headings)?;
            part.set_blob(output);
            Ok(index)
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
        let after = without_table_part(xml, &id)?;
        self.staged.update(|opc| {
            let part = opc.get_part_mut(&uri)?;
            part.set_blob(after);
            part.rels_mut().remove(&id);
            remove_unreferenced(opc, &target);
            Ok(())
        })
    }
}

#[cold]
fn without_table_part(xml: &[u8], id: &str) -> Result<Vec<u8>> {
    let layout = WorksheetLayout::for_settings(xml)?;
    let missing = || invalid("missing worksheet table reference");
    let span = &layout.child("tableParts").ok_or_else(missing)?.span;
    let body = &xml[span.clone()];
    let mut reader = quick_xml::Reader::from_reader(body);
    let mut found = None;
    let mut count = 0u32;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(malformed)?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"tablePart" => {
                count += 1;
                let selected = e.unchecked_attributes().flatten().any(|a| {
                    a.key.local_name().as_ref() == b"id" && a.value.as_ref() == id.as_bytes()
                });
                if open {
                    reader.read_to_end(e.name()).map_err(malformed)?;
                }
                if selected {
                    found = Some(start..reader.buffer_position() as usize);
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let part = found.ok_or_else(missing)?;
    if count == 1 {
        return Ok(splice(xml, span.clone(), &[]));
    }
    let body = attrs(
        &splice(body, part, &[]),
        &[("count", Some((count - 1).to_string()))],
    )?;
    Ok(splice(xml, span.clone(), &body))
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

// The general cell writer preserves whitespace on every inline string.
// CT_Rst.t is simple content in both schemas. Omit the redundant attribute
// only on the fresh plain headings that have no boundary whitespace.
#[cold]
fn plain_headings(
    xml: &mut Vec<u8>,
    layout: &WorksheetLayout,
    mut headings: &[String],
) -> Result<()> {
    const SPACE: &[u8] = br#" xml:space="preserve""#;
    if headings.is_empty() {
        return Ok(());
    }
    let span = layout
        .child("sheetData")
        .ok_or_else(|| invalid("missing sheetData"))?
        .span
        .clone();
    let mut reader = quick_xml::Reader::from_reader(&xml[span.clone()]);
    let mut remove = Vec::new();
    let mut selected = false;
    while let Some(at) = headings.first() {
        match reader.read_event().map_err(malformed)? {
            Event::Start(e) if e.local_name().as_ref() == b"c" => {
                let address = litchi_ooxml_common::xml::unqualified_attribute_value(
                    &e,
                    b"r",
                    reader.decoder(),
                )?;
                selected = address.as_ref() == Some(at);
            },
            Event::Start(e) if selected && e.local_name().as_ref() == b"t" => {
                if e.as_ref().ends_with(SPACE) {
                    remove.push(span.start + reader.buffer_position() as usize - 1 - SPACE.len());
                }
                selected = false;
                headings = &headings[1..];
            },
            Event::End(e) if e.local_name().as_ref() == b"c" => selected = false,
            Event::Eof => break,
            _ => {},
        }
    }
    for (i, &at) in remove.iter().enumerate() {
        let end = remove.get(i + 1).copied().unwrap_or(xml.len());
        xml.copy_within(at + SPACE.len()..end, at - i * SPACE.len());
    }
    xml.truncate(xml.len() - remove.len() * SPACE.len());
    Ok(())
}
