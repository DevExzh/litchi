//! Worksheet table ownership and its cell and package changes.

use super::{
    Commit, Edit, Event, Rect, Result, WorksheetLayout, attrs, invalid, malformed, splice,
};
use crate::part_edit::{exclusively_owned, remove_unreferenced};
use crate::sheet::key;
use crate::workbook::worksheet::{parse_pivot, related_names};
use crate::{Address, EditOptions, Error, Formula, Package, Table, TotalsRowFunction as Function};
use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::{content_type::SML_TABLE, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage};
use std::collections::{HashMap, HashSet};

fn identity(package: &OpcPackage, table: &mut Table) -> Result<()> {
    let catalog =
        crate::raw::parse_catalog(package.main_document_part()?.blob(), &package.read_limits())?;
    let mut used: HashSet<_> = catalog.defined_names.iter().map(|n| key(&n.name)).collect();
    let mut ids = HashSet::new();
    for part in package
        .iter_parts()
        .filter(|p| p.content_type() == SML_TABLE)
    {
        let other = crate::parse_table_xml(package.get_part(part.partname())?.blob())?
            .ok_or_else(|| invalid("missing table"))?;
        ids.insert(other.id);
        used.insert(key(&other.name));
        used.insert(key(&other.display_name));
    }
    table.id = (1..=u32::MAX)
        .find(|n| !ids.contains(n))
        .ok_or_else(|| invalid("no free table ID"))?;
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

fn complete_columns(table: &mut Table) -> Result<()> {
    let mut seen = HashSet::new();
    let mut next = HashMap::new();
    for (i, column) in table.columns.iter_mut().enumerate() {
        column.id = i as u32 + 1;
        if column.name.is_empty() {
            column.name = format!("Column{}", column.id);
        }
        let base = key(&column.name);
        if !seen.insert(base.clone()) {
            let suffix = next.entry(base).or_insert(2);
            loop {
                let candidate = format!("{}{suffix}", column.name);
                *suffix += 1;
                if seen.insert(key(&candidate)) {
                    column.name = candidate;
                    break;
                }
            }
        }
        if column.name.encode_utf16().count() > 255
            || column.name.contains(['\t', '\r', '\n'])
            || crate::raw::strings::decode_spreadsheet_text(&column.name)? != column.name
        {
            return Err(invalid(
                "use table headings of at most 255 characters without control or Excel escape sequences",
            ));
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
        for part in related_names(
            self.opc().get_part(&uri)?.rels(),
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
        )? {
            let pivot = parse_pivot(edit.staged.blob(&part)?)?;
            if crate::merge::overlaps(area, Rect::from_a1(&pivot.location_ref.replace('$', ""))?) {
                return Err(Error::Unsupported {
                    feature: "a table overlapping a pivot table",
                });
            }
        }
        identity(self.opc(), &mut table)?;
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
        for (i, column) in table.columns.iter_mut().enumerate() {
            if column.totals_row_function == Some(Function::Custom) {
                let grid = self
                    .workbook_ref()
                    .sheet(sheet)?
                    .ok_or_else(|| invalid("missing sheet"))?;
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
        let mut data = crate::write_table_xml(&table)?;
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
                    if ws.set_coalesced(at, column.name.as_str())?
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
                    ws.set(
                        Address::at(end - 1, col)?,
                        Formula::new(format!("SUBTOTAL({code},{})", range.a1()))?,
                    )?;
                }
            }
        }
        let cells = cells.commit()?.into_package();
        let layout = WorksheetLayout::for_settings(cells.opc().get_part(&uri)?.blob())?;
        if layout.strict {
            data = String::from_utf8(data)
                .map_err(malformed)?
                .replacen(
                    "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                    "http://purl.oclc.org/ooxml/spreadsheetml/main",
                    1,
                )
                .into_bytes();
        }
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
            let mut output = table_parts(part.blob(), &layout, &id, names.len(), true)?;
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
                feature: "removing a shared or referenced table",
            });
        }
        let rels = opc.get_part(&uri)?.rels();
        let id = rels
            .iter()
            .find(|r| r.target_partname().is_ok_and(|part| part == target))
            .ok_or_else(|| invalid("missing table relationship"))?
            .r_id()
            .to_owned();
        let count = related_names(rels, &[rt::TABLE, rt::STRICT_TABLE])?.len();
        let after = table_parts(
            xml,
            &WorksheetLayout::for_settings(xml)?,
            &id,
            count - 1,
            false,
        )?;
        let opc = self.staged.opc_mut()?;
        let part = opc.get_part_mut(&uri)?;
        part.set_blob(after);
        part.rels_mut().remove(&id);
        remove_unreferenced(opc, &target);
        self.staged.touch(&target);
        self.staged.touch(&uri);
        Ok(())
    }
}

fn table_parts(
    xml: &[u8],
    layout: &WorksheetLayout,
    id: &str,
    count: usize,
    add: bool,
) -> Result<Vec<u8>> {
    let prefix = &layout.prefix;
    let ns = layout.relationship_namespace();
    let item = format!(r#"<{prefix}tablePart xmlns:r="{ns}" r:id="{id}"/>"#);
    let Some(child) = layout.child("tableParts") else {
        if !add {
            return Err(invalid("missing tableParts"));
        }
        let at = layout.insertion("tableParts");
        let body = format!(r#"<{prefix}tableParts count="{count}">{item}</{prefix}tableParts>"#);
        return Ok(splice(xml, at..at, body.as_bytes()));
    };
    let body = &xml[child.span.clone()];
    let mut reader = quick_xml::Reader::from_reader(body);
    let edited = loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(malformed)? {
            Event::End(e) if add && e.local_name().as_ref() == b"tableParts" => {
                break splice(body, start..start, item.as_bytes());
            },
            Event::Empty(e) if add && e.local_name().as_ref() == b"tableParts" => {
                let mut expanded = body[..body.len() - 2].to_vec();
                expanded.extend_from_slice(b">");
                expanded.extend_from_slice(item.as_bytes());
                expanded.extend_from_slice(b"</");
                expanded.extend_from_slice(e.name().as_ref());
                expanded.push(b'>');
                break expanded;
            },
            Event::Start(e) | Event::Empty(e)
                if !add && e.local_name().as_ref() == b"tablePart" =>
            {
                if e.checked_attributes().flatten().any(|a| {
                    a.key.local_name().as_ref() == b"id" && a.value.as_ref() == id.as_bytes()
                }) {
                    if !body[..reader.buffer_position() as usize].ends_with(b"/>") {
                        reader.read_to_end(e.name()).map_err(malformed)?;
                    }
                    if count == 0 {
                        return Ok(splice(xml, child.span.clone(), &[]));
                    }
                    break splice(body, start..reader.buffer_position() as usize, &[]);
                }
            },
            Event::Eof => return Err(invalid("cannot locate tablePart in worksheet")),
            _ => {},
        }
    };
    let edited = attrs(&edited, &[("count", Some(count.to_string()))])?;
    Ok(splice(xml, child.span.clone(), &edited))
}

// The general cell writer preserves whitespace on every inline string.
// CT_Rst.t is simple content in both schemas. Omit the redundant attribute
// only on the fresh plain headings that have no boundary whitespace.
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
                selected = e
                    .checked_attributes()
                    .flatten()
                    .any(|a| a.key.as_ref() == b"r" && a.value.as_ref() == at.as_bytes());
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
