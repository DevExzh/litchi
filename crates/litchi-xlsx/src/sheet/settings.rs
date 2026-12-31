//! Resource-preserving edits of worksheet views, tab colours, and sheet settings.

use crate::error::{Result, invalid, malformed};
use crate::part_edit::{Staged, WorksheetLayout, family};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_sheet::{Cell, Rect, view::Scale};
use quick_xml::events::Event;
use std::ops::Range;

mod page;
pub(crate) mod print;
mod table_name;
mod tables;
pub use print::{PrintAlternatives, PrintDetails};
pub(crate) use tables::totals::sync_totals;
pub use tables::{NewTable, complete_columns, holds_total};

family!("worksheet settings");

pub(crate) fn table_rows_fit(rows: u32, headers: u32, totals: u32, allow_empty: bool) -> bool {
    rows > totals
        && headers
            .checked_add(totals)
            .is_some_and(|edges| rows > edges || (rows == edges && allow_empty))
}

/// A tab colour to store in a worksheet's properties.
#[derive(Debug, Clone, Copy)]
pub enum Color {
    /// Red, green, blue and alpha channels.
    Rgba([u8; 4]),
    /// Theme colour index and signed spreadsheet tint.
    Theme { index: u32, tint: f64 },
}

/// A partial worksheet edit. An absent field preserves the original setting.
#[derive(Debug, Default)]
pub struct Change {
    /// Change the frozen-pane anchor, or clear it.
    pub freeze: Option<Option<Cell>>,
    /// Set the current zoom percentage.
    pub zoom: Option<Scale>,
    /// Set or clear the worksheet tab colour.
    pub tab_color: Option<Option<Color>>,
    /// Enable or remove worksheet protection.
    pub protect: Option<bool>,
    /// Set or remove the sheet-scoped print area.
    pub print_area: Option<Option<Rect>>,
}

/// A detached, part-level worksheet edit.
pub struct Edit {
    staged: Staged,
    inputs_changed: bool,
}

impl crate::Package {
    /// Start an edit of worksheet settings under explicit patch limits.
    pub fn edit_worksheet_settings(&self, options: crate::EditOptions) -> Result<Edit> {
        Ok(Edit {
            inputs_changed: false,
            staged: Staged::new_with_options(self, "edit_worksheet_settings", options)?,
        })
    }
}

impl Edit {
    /// Change the selected worksheet, preserving unselected views and properties.
    pub fn set(&mut self, sheet: usize, change: &Change) -> Result<()> {
        if change.print_area.is_some() {
            let mut candidate = Self {
                staged: self.staged.clone(),
                inputs_changed: self.inputs_changed,
            };
            candidate.apply(sheet, change)?;
            *self = candidate;
            Ok(())
        } else {
            self.apply(sheet, change)
        }
    }

    fn apply(&mut self, sheet: usize, change: &Change) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        if change.zoom.is_some()
            || change.freeze.is_some()
            || change.tab_color.is_some()
            || change.protect.is_some()
        {
            let xml = self.staged.blob(&uri)?;
            let after = edit_sheet(xml, change)?;
            self.staged.replace_blob(&uri, after)?;
        }
        if let Some(area) = change.print_area {
            self.set_print_areas(sheet, area.as_slice())?;
        }
        Ok(())
    }

    /// Replace the selected sheet's complete print area. An empty slice clears it.
    pub fn set_print_areas(&mut self, sheet: usize, areas: &[Rect]) -> Result<()> {
        self.staged.worksheet(sheet)?;
        let workbook = self.staged.opc().main_document_part()?;
        let catalog = crate::raw::parse_catalog(workbook.blob(), &self.staged.opc().read_limits())?;
        let sheet_name = &catalog
            .sheets
            .get(sheet)
            .ok_or_else(|| invalid("missing worksheet"))?
            .name;
        let scope = u32::try_from(sheet).map_err(malformed)?;
        let mut names = catalog.defined_names;
        use litchi_sheet::names::{BuiltinName, NameScope};
        let index = crate::workbook::name_use::table(&names)
            .builtin(BuiltinName::PrintArea, NameScope::Sheet(sheet))
            .map(|entry| entry.ordinal);
        match (index, areas.is_empty()) {
            (Some(i), true) => {
                names.remove(i);
            },
            (index, false) => {
                let absolute =
                    |cell: Cell| format!("${}${}", cell.column().a1(), cell.row().get() + 1);
                let sheet = sheet_name.replace('\'', "''");
                let mut parts = Vec::with_capacity(areas.len());
                for area in areas {
                    let (r, c) = area.end();
                    parts.push(format!(
                        "'{sheet}'!{}:{}",
                        absolute(area.start()),
                        absolute(Cell::at(r - 1, c - 1)?)
                    ));
                }
                let reference = parts.join(",");
                if let Some(i) = index {
                    names[i].reference = reference;
                } else {
                    names.push(crate::raw::DefinedName {
                        name: "_xlnm.Print_Area".into(),
                        reference,
                        local_sheet_id: Some(scope),
                        ..Default::default()
                    });
                }
            },
            (None, true) => return Ok(()),
        }
        self.replace_defined_names(&names)?;
        Ok(())
    }

    fn table_uri(&self, sheet: usize, table: usize) -> Result<litchi_opc::PackURI> {
        use litchi_opc::constants::relationship_type as rt;
        let uri = self.staged.worksheet(sheet)?;
        let names = crate::workbook::worksheet::related_names(
            self.staged.opc().get_part(&uri)?.rels(),
            &[rt::TABLE, rt::STRICT_TABLE],
        )?;
        let uri = names
            .get(table)
            .ok_or_else(|| invalid("table index outside the selected worksheet"))?;
        Ok(uri.clone())
    }

    fn check_table_area(
        &self,
        sheet: usize,
        table: &litchi_opc::PackURI,
        before: Option<Rect>,
        area: Rect,
    ) -> Result<()> {
        use litchi_opc::constants::relationship_type as rt;

        // Shrinking within the old rectangle cannot introduce an overlap.
        if let Some(before) = before
            && before.contains(area.start())
            && area.end().0 <= before.end().0
            && area.end().1 <= before.end().1
        {
            return Ok(());
        }
        let conflicts = |other| {
            crate::merge::overlaps(area, other)
                && before.is_none_or(|old| !crate::merge::overlaps(old, other))
        };
        let uri = self.staged.worksheet(sheet)?;
        let xml = self.staged.blob(&uri)?;
        let conflict = || Error::Unsupported {
            feature: "a table range overlapping another table, a worksheet filter, merged cells, an array formula, a data table or a pivot table",
        };
        if crate::workbook::cell_search::new_overlap(xml, area, before)? {
            return Err(conflict());
        }
        if memchr::memmem::find(xml, b"autoFilter").is_some()
            && let Some(filter) = crate::auto_filter::parse_auto_filter(xml)?
            && let Some(reference) = filter.reference()
            && conflicts(Rect::from_a1(&reference.as_str().replace('$', ""))?)
        {
            return Err(conflict());
        }
        let rels = self.staged.opc().get_part(&uri)?.rels();
        let mut others = Vec::new();
        for pivot in crate::workbook::worksheet::related_names(
            rels,
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
        )? {
            let pivot = crate::workbook::worksheet::parse_pivot(self.staged.blob(&pivot)?)?;
            others.push(Rect::from_a1(&pivot.location_ref.replace('$', ""))?);
        }
        for other in
            crate::workbook::worksheet::related_names(rels, &[rt::TABLE, rt::STRICT_TABLE])?
        {
            if &other != table {
                let other = crate::table::parse_table_xml(self.staged.blob(&other)?)?
                    .ok_or_else(|| invalid("missing adjacent table"))?;
                others.push(other.range()?);
            }
        }
        if others.into_iter().any(conflicts) {
            return Err(conflict());
        }
        Ok(())
    }

    /// Change a table's rectangular range or header and totals visibility.
    /// The range must keep the declared columns and leave room for its header and totals rows.
    pub fn set_table_layout(
        &mut self,
        sheet: usize,
        table: usize,
        reference: Option<Rect>,
        header: Option<bool>,
        total: Option<bool>,
    ) -> Result<bool> {
        let uri = self.table_uri(sheet, table)?;
        let xml = self.staged.blob(&uri)?;
        let before = crate::table::parse_table_xml(xml)?
            .ok_or_else(|| invalid("missing table definition"))?;
        let before_range = before.range()?;
        let mut range = reference.unwrap_or(before_range);
        let headers = header
            .map(u32::from)
            .unwrap_or(before.header_row_count.unwrap_or(1));
        let totals = total
            .map(u32::from)
            .unwrap_or(before.totals_row_count.unwrap_or(0));
        let old_totals = before.totals_row_count.unwrap_or(0);
        let grows = old_totals == 0 && totals > 0;
        if reference.is_none() && old_totals > 0 && totals == 0 {
            let (end_row, end_col) = range.end();
            range = Rect::new(
                range.start(),
                end_row
                    .checked_sub(old_totals)
                    .ok_or_else(|| invalid("invalid table totals row count"))?,
                end_col,
            )?;
        }
        if range.columns() as usize != before.columns.len() {
            return Err(invalid("the table range must keep its columns"));
        }
        // A table that a file stores without data rows can still be changed.
        let empty = before_range.rows() <= before.header_row_count.unwrap_or(1) + old_totals;
        let inside = if grows { 0 } else { totals };
        if !table_rows_fit(range.rows(), headers, inside, empty) {
            return Err(Error::Unsupported {
                feature: "a table without a data row besides its header and totals",
            });
        }
        if range != before_range {
            self.check_table_area(sheet, &uri, Some(before_range), range)?;
        }
        if grows {
            range = self.add_total_row(sheet, &uri, range, false)?.0;
        }
        let start = table_root(xml)?.0;
        let mut changes = Vec::new();
        if range != before_range {
            changes.push(("ref", Some(range.a1())));
        }
        if let Some(header) = header {
            changes.push(("headerRowCount", Some(u8::from(header).to_string())));
        }
        if let Some(total) = total {
            changes.push(("totalsRowCount", Some(u8::from(total).to_string())));
            changes.push(("totalsRowShown", Some(u8::from(total).to_string())));
        }
        let mut body = attrs(&xml[start..], &changes)?;
        if let Some(filter) = child(&body, "autoFilter")? {
            let end = range.end();
            let area = Rect::new(range.start(), end.0 - totals, end.1)?;
            let updated = if headers == 0 {
                Vec::new()
            } else {
                attrs(&body[filter.whole.clone()], &[("ref", Some(area.a1()))])?
            };
            body = splice(&body, filter.whole, &updated);
        } else if headers == 1 && before.header_row_count == Some(0) {
            // Hiding the header row removed the filter buttons with it.
            let (_, at, prefix) = table_root(&body)?;
            let end = range.end();
            let area = Rect::new(range.start(), end.0 - totals, end.1)?.a1();
            let filter = format!(r#"<{prefix}autoFilter ref="{area}"/>"#);
            body = splice(&body, at..at, filter.as_bytes());
        }
        let output = splice(xml, start..xml.len(), &body);
        crate::table::parse_table_xml(&output)?.ok_or_else(|| invalid("invalid edited table"))?;
        let changed = self.staged.replace_blob(&uri, output)?;
        self.inputs_changed |= changed;
        Ok(changed)
    }

    /// Change a table's style options. Other properties and extensions retain their XML.
    pub fn set_table_style(
        &mut self,
        sheet: usize,
        table: usize,
        style: &crate::table::TableStyleInfo,
    ) -> Result<bool> {
        let uri = self.table_uri(sheet, table)?;
        let xml = self.staged.blob(&uri)?;
        let start = table_root(xml)?.0;
        let body = &xml[start..];
        let flags = [
            ("name", style.name.clone()),
            (
                "showFirstColumn",
                style.show_first_column.map(|v| u8::from(v).to_string()),
            ),
            (
                "showLastColumn",
                style.show_last_column.map(|v| u8::from(v).to_string()),
            ),
            (
                "showRowStripes",
                style.show_row_stripes.map(|v| u8::from(v).to_string()),
            ),
            (
                "showColumnStripes",
                style.show_column_stripes.map(|v| u8::from(v).to_string()),
            ),
        ];
        let (span, tag) = if let Some(element) = child(body, "tableStyleInfo")? {
            let tag = attrs(&body[element.whole.clone()], &flags)?;
            (element.whole, tag)
        } else {
            let columns =
                child(body, "tableColumns")?.ok_or_else(|| invalid("missing table columns"))?;
            let q = columns.name.rsplit_once(':').map_or_else(
                || "tableStyleInfo".into(),
                |(p, _)| format!("{p}:tableStyleInfo"),
            );
            let at = columns.whole.end;
            (at..at, attrs(format!("<{q}/>").as_bytes(), &flags)?)
        };
        let output = splice(xml, start + span.start..start + span.end, &tag);
        crate::table::parse_table_xml(&output)?.ok_or_else(|| invalid("missing edited table"))?;
        self.staged.replace_blob(&uri, output)
    }

    /// Replace the defined-name catalog while preserving unrelated workbook XML.
    pub fn replace_defined_names(&mut self, names: &[crate::raw::DefinedName]) -> Result<bool> {
        let book = self.staged.opc().main_document_part()?;
        let uri = book.partname().clone();
        let bytes = crate::raw::catalog_edit::replace_defined_names(book.blob(), names)?;
        let catalog = crate::raw::parse_catalog(book.blob(), &self.staged.opc().read_limits())?;
        crate::workbook::name_use::CatalogChange::new(&catalog.defined_names, names)
            .guard(self.staged.opc())?;
        let changed = self.staged.replace_blob(&uri, bytes)?;
        self.inputs_changed |= changed;
        Ok(changed)
    }

    /// Publish the changed parts.
    pub fn commit(mut self) -> Result<Commit> {
        if self.inputs_changed {
            use crate::workbook::edit::arrays;
            let book = self.staged.source_workbook().clone();
            arrays::invalidate_settings(&book, &mut self.staged, arrays::Event::Values)?;
        }
        Ok(Commit::new(self.staged.commit()?))
    }
}

#[derive(Clone)]
struct Element {
    whole: Range<usize>,
    name: String,
}

// All offsets are relative to the same short worksheet-child fragment.
fn child(xml: &[u8], local: &str) -> Result<Option<Element>> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut depth = 0usize;
    let mut found = None;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(malformed)?;
        let end = reader.buffer_position() as usize;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                if depth == 1 && e.local_name().as_ref() == local.as_bytes() && found.is_none() {
                    let element = Element {
                        whole: start..end,
                        name: std::str::from_utf8(e.name().as_ref())
                            .map_err(malformed)?
                            .to_owned(),
                    };
                    if empty {
                        return Ok(Some(element));
                    }
                    found = Some(element);
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1
                    && let Some(mut e) = found.take()
                {
                    e.whole.end = end;
                    return Ok(Some(e));
                }
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
    }
}

fn splice(bytes: &[u8], span: Range<usize>, replacement: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(bytes.len() - span.len() + replacement.len());
    out.extend_from_slice(&bytes[..span.start]);
    out.extend_from_slice(replacement);
    out.extend_from_slice(&bytes[span.end..]);
    out
}

/// Where the root tag of a table part starts and ends, and its prefix.
#[inline(never)]
fn table_root(xml: &[u8]) -> Result<(usize, usize, String)> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(malformed)? {
            Event::Start(e) if e.local_name().as_ref() == b"table" => {
                let name = String::from_utf8_lossy(e.name().into_inner()).into_owned();
                let prefix = name.strip_suffix("table").unwrap_or_default().to_owned();
                return Ok((start, reader.buffer_position() as usize, prefix));
            },
            Event::Decl(_) | Event::Text(_) | Event::PI(_) | Event::Comment(_) => {},
            _ => return Err(invalid("missing table root")),
        }
    }
}

// Rewrite only an opening tag. Each untouched attribute retains its escaped value.
pub(crate) fn attrs(xml: &[u8], changes: &[(&str, Option<String>)]) -> Result<Vec<u8>> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let event = reader.read_event().map_err(malformed)?;
    let empty = matches!(event, Event::Empty(_));
    let element = match event {
        Event::Start(e) | Event::Empty(e) => e,
        _ => return Err(invalid("expected a worksheet element")),
    };
    let mut tag = quick_xml::events::BytesStart::from_content(
        std::str::from_utf8(element.name().as_ref())
            .map_err(malformed)?
            .to_owned(),
        element.name().as_ref().len(),
    );
    for a in element.checked_attributes() {
        let a = a.map_err(malformed)?;
        if !changes.iter().any(|(k, _)| k.as_bytes() == a.key.as_ref()) {
            tag.push_attribute(a);
        }
    }
    for (key, val) in changes {
        if let Some(value) = val {
            tag.push_attribute((*key, value.as_str()));
        }
    }
    let mut writer = quick_xml::Writer::new(Vec::new());
    writer
        .write_event(if empty {
            Event::Empty(tag)
        } else {
            Event::Start(tag)
        })
        .map_err(malformed)?;
    let mut out = writer.into_inner();
    out.extend_from_slice(&xml[reader.buffer_position() as usize..]);
    Ok(out)
}

fn set_child(
    xml: &[u8],
    name: &str,
    make: impl Fn(Option<&[u8]>, &str) -> Result<Option<Vec<u8>>>,
) -> Result<Vec<u8>> {
    edit_child(xml, name, &make)
}

type ChildEdit<'a> = dyn Fn(Option<&[u8]>, &str) -> Result<Option<Vec<u8>>> + 'a;

// Share the XML splice across the different worksheet and table edits.
#[inline(never)]
fn edit_child(xml: &[u8], name: &str, make: &ChildEdit<'_>) -> Result<Vec<u8>> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let e = reader.read_event().map_err(malformed)?;
    let empty = matches!(e, Event::Empty(_));
    let root = match e {
        Event::Start(e) | Event::Empty(e) => std::str::from_utf8(e.name().as_ref())
            .map_err(malformed)?
            .to_owned(),
        _ => return Err(invalid("expected worksheet settings markup")),
    };
    let prefix = root.rsplit_once(':').map_or("", |(pre, _)| pre);
    let qname = if prefix.is_empty() {
        name.to_owned()
    } else {
        format!("{prefix}:{name}")
    };
    let opening = reader.buffer_position() as usize;
    let existing = child(xml, name)?;
    let actual = existing
        .as_ref()
        .map_or(qname.as_str(), |e| e.name.as_str());
    let replacement = make(existing.as_ref().map(|e| &xml[e.whole.clone()]), actual)?;
    if let Some(e) = existing {
        return Ok(splice(
            xml,
            e.whole,
            replacement.as_deref().unwrap_or_default(),
        ));
    }
    let Some(replacement) = replacement else {
        return Ok(xml.to_vec());
    };
    if empty {
        let mut out = xml[..opening - 2].to_vec();
        out.push(b'>');
        out.extend(replacement);
        out.extend(format!("</{root}>").bytes());
        return Ok(out);
    }
    // The page setup properties follow the tab colour and outline.
    let at = if name == "totalsRowFormula" {
        child(xml, "calculatedColumnFormula")?.map_or(opening, |e| e.whole.end)
    } else if name == "pageSetUpPr" {
        child(xml, "extLst")?
            .map(|e| e.whole.start)
            .or_else(|| xml.iter().rposition(|&b| b == b'<'))
            .ok_or_else(|| invalid("missing sheetPr end tag"))?
    } else {
        opening
    };
    Ok(splice(xml, at..at, &replacement))
}

fn edit_sheet(xml: &[u8], change: &Change) -> Result<Vec<u8>> {
    let layout = WorksheetLayout::for_settings(xml)?;
    let mut edits = Vec::new();
    for (name, requested) in [
        ("sheetPr", change.tab_color.is_some()),
        (
            "sheetViews",
            change.freeze.is_some() || change.zoom.is_some(),
        ),
        ("sheetProtection", change.protect.is_some()),
    ] {
        if !requested {
            continue;
        }
        let existing = layout.child(name);
        let span = existing.map(|e| e.span.clone()).unwrap_or_else(|| {
            let i = layout.insertion(name);
            i..i
        });
        let default = format!("<{}{name}/>", layout.prefix);
        let source = existing.map_or(default.as_bytes(), |e| &xml[e.span.clone()]);
        let updated = match name {
            "sheetPr" => set_child(source, "tabColor", |old, q| {
                let Some(Some(color)) = change.tab_color else {
                    return Ok(None);
                };
                let base = format!("<{q}/>");
                let mut values = vec![
                    ("auto", None),
                    ("indexed", None),
                    ("rgb", None),
                    ("theme", None),
                    ("tint", None),
                ];
                match color {
                    Color::Rgba([r, g, b, a]) => {
                        values[2].1 = Some(format!("{a:02X}{r:02X}{g:02X}{b:02X}"))
                    },
                    Color::Theme { index, tint } if index <= 11 && (-1.0..=1.0).contains(&tint) => {
                        values[3].1 = Some(index.to_string());
                        if tint != 0.0 {
                            values[4].1 = Some(tint.to_string());
                        }
                    },
                    _ => return Err(invalid("invalid worksheet theme colour")),
                }
                attrs(old.unwrap_or(base.as_bytes()), &values).map(Some)
            })?,
            "sheetViews" => set_child(source, "sheetView", |old, q| {
                let base = format!("<{q} workbookViewId=\"0\"/>");
                let mut view = old.unwrap_or(base.as_bytes()).to_vec();
                if let Some(zoom) = change.zoom {
                    view = attrs(&view, &[("zoomScale", Some(zoom.get().to_string()))])?;
                }
                if let Some(freeze) = change.freeze {
                    view = set_child(&view, "pane", |old, q| {
                        let Some(at) =
                            freeze.filter(|at| at.row().get() != 0 || at.column().get() != 0)
                        else {
                            return Ok(None);
                        };
                        let (r, c) = (at.row().get(), at.column().get());
                        let active = match (r, c) {
                            (0, _) => "topRight",
                            (_, 0) => "bottomLeft",
                            _ => "bottomRight",
                        };
                        let base = format!("<{q}/>");
                        attrs(
                            old.unwrap_or(base.as_bytes()),
                            &[
                                ("state", Some("frozen".into())),
                                ("topLeftCell", Some(at.a1())),
                                ("activePane", Some(active.into())),
                                ("xSplit", (c != 0).then(|| c.to_string())),
                                ("ySplit", (r != 0).then(|| r.to_string())),
                            ],
                        )
                        .map(Some)
                    })?;
                }
                Ok(Some(view))
            })?,
            _ if change.protect == Some(true) => attrs(source, &[("sheet", Some("1".into()))])?,
            _ => Vec::new(),
        };
        if existing.is_none() && (updated == default.as_bytes() || updated.is_empty()) {
            continue;
        }
        if updated.as_slice() != &xml[span.clone()] {
            edits.push((span, updated));
        }
    }
    litchi_core::private::sort_by_key(&mut edits, |(s, _)| s.start);
    let mut output = Vec::with_capacity(xml.len());
    let mut start = 0;
    for (span, bytes) in edits {
        output.extend_from_slice(&xml[start..span.start]);
        output.extend(bytes);
        start = span.end;
    }
    output.extend_from_slice(&xml[start..]);
    Ok(output)
}
