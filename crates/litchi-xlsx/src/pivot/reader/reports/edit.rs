//! Checked presentation edits of a single existing worksheet pivot.

use super::super::validation::{optional_bool, optional_u32};
use super::{Layout, Settings, Style, Tag, cache_name, optional_xstring, table_names, visit};
use crate::error::{Result, invalid, malformed};
use crate::part_edit::{Staged, exclusively_owned};
use crate::sheet::settings::{Commit, attrs};
use crate::source_limits::validate_xml_limits;
use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::events::BytesStart;
use std::ops::Range;

impl crate::Package {
    /// Update one existing PivotTable by zero-based worksheet and report index.
    /// Changes to the rendered grid request a refresh of its shared cache on load.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous owners, dependent renames and refreshes without
    /// a refreshable internal worksheet source.
    pub fn set_pivot_settings(
        &self,
        sheet: usize,
        index: usize,
        change: &Settings,
        options: crate::EditOptions,
    ) -> Result<Commit> {
        let mut stage = Staged::new_with_options(self, "set_pivot_settings", options)?;
        let pkg = stage.opc();
        let names = table_names(pkg.get_part(&stage.worksheet(sheet)?)?.rels())?;
        let uri = names
            .get(index)
            .ok_or_else(|| invalid("missing pivot table"))?;
        let part = pkg.get_part(uri)?;
        if part.content_type() != ct::SML_PIVOT_TABLE || !exclusively_owned(pkg, [uri])? {
            return Err(invalid("expected a worksheet-owned pivot table"));
        }
        let xml = part.blob();
        let limits = pkg.read_limits();
        validate_xml_limits(xml, limits)?;
        let parsed = super::parse(xml, "")?;
        let outer_row = parsed.row_indexes.first().copied();
        let table = parsed.build()?;
        if let Some(name) = &change.name
            && *name != table.name
        {
            for other in pkg.iter_parts() {
                if other.content_type() == ct::SML_PIVOT_TABLE && other.partname() != uri {
                    let bytes = pkg.get_part(other.partname())?.blob();
                    validate_xml_limits(bytes, limits)?;
                    if crate::sheet::equivalent(
                        &crate::workbook::worksheet::parse_pivot(bytes)?.name,
                        name,
                    ) {
                        return Err(invalid("pivot table name already in use"));
                    }
                }
                let ty = other.content_type().to_ascii_lowercase();
                if ["chart", "slicer", "timeline"]
                    .iter()
                    .any(|s| ty.contains(s))
                {
                    return Err(invalid(
                        "pivot rename requires updating charts, slicers or timelines",
                    ));
                }
            }
        }
        let (output, grid_changed) = rewrite(xml, change, outer_row)?;
        validate_xml_limits(&output, limits)?;
        // The saved worksheet and rowItems/colItems are refreshed together
        // by the spreadsheet application. The field items must be valid now.
        if grid_changed {
            let cache = cache_name(part.rels()).ok_or_else(|| invalid("missing pivot cache"))?;
            let bytes = refresh(pkg, &cache, table.cache_id)?;
            validate_xml_limits(&bytes, limits)?;
            stage.replace_blob(&cache, bytes)?;
        }
        stage.replace_blob(uri, output)?;
        Ok(Commit::new(stage.commit()?))
    }
}

fn refresh(pkg: &OpcPackage, uri: &PackURI, id: u32) -> Result<Vec<u8>> {
    let book = pkg.main_document_part()?;
    let limits = pkg.read_limits();
    let catalog = crate::raw::parse_catalog(book.blob(), &limits)?;
    let link = catalog
        .pivot_caches
        .iter()
        .find(|c| c.cache_id == id)
        .and_then(|c| book.rels().get(&c.relationship_id))
        .filter(|r| {
            !r.is_external()
                && matches!(
                    r.reltype(),
                    rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
                )
        })
        .ok_or_else(|| invalid("missing workbook pivot cache"))?;
    let part = pkg.get_part(uri)?;
    if link.target_partname()? != *uri || part.content_type() != ct::SML_PIVOT_CACHE_DEFINITION {
        return Err(invalid("inconsistent pivot cache relationship"));
    }
    let xml = part.blob();
    validate_xml_limits(xml, limits)?;
    let definition = super::cache_metadata(xml)?;
    let start = definition.root;
    if !definition.worksheet
        || !definition.enable_refresh
        || definition.linked
        || definition.source_name.is_some()
        || !catalog
            .sheets
            .iter()
            .any(|s| Some(&s.name) == definition.source_worksheet.as_ref())
    {
        return Err(invalid(
            "pivot layout requires a refreshable local worksheet range",
        ));
    }
    let range = definition
        .source_ref
        .as_deref()
        .ok_or_else(|| invalid("missing pivot source range"))?;
    super::super::validation::validate_cell_range(range, "pivot source")?;
    if definition.refresh_on_load {
        return Ok(xml.to_vec());
    }
    let mut out = xml[..start].to_vec();
    out.extend(attrs(
        &xml[start..],
        &[("refreshOnLoad", Some("1".into()))],
    )?);
    Ok(out)
}

// Only emit attributes whose effective value changes. Keep the original
// bytes for an explicit default and the original spelling of equal values.
type Changes = Vec<(&'static str, Option<String>)>;

fn flags(
    changes: &mut Changes,
    e: Option<&BytesStart<'_>>,
    settings: &[(&'static str, Option<bool>, bool)],
) -> Result<()> {
    for &(key, requested, default) in settings {
        let Some(value) = requested else { continue };
        let old = if let Some(e) = e {
            optional_bool(e, key.as_bytes(), e.decoder(), key)?
        } else {
            None
        };
        if old.unwrap_or(default) != value {
            changes.push((key, Some(u8::from(value).to_string())));
        }
    }
    Ok(())
}

fn text(
    changes: &mut Changes,
    e: Option<&BytesStart<'_>>,
    key: &'static str,
    requested: Option<&str>,
) -> Result<()> {
    let Some(value) = requested else {
        return Ok(());
    };
    let old = if let Some(e) = e {
        optional_xstring(e, key.as_bytes(), e.decoder())?
    } else {
        None
    };
    if old
        .as_deref()
        .or((key == "grandTotalCaption").then_some("Grand Total"))
        == Some(value)
    {
        return Ok(());
    }
    // [MS-OI29500] 2.1.787 limits PivotTable captions to 255 characters.
    if value.trim().is_empty()
        || value.chars().any(char::is_control)
        || value.encode_utf16().count() > 255
    {
        return Err(invalid(
            "expected a pivot name or caption of 1 to 255 characters",
        ));
    }
    changes.push((
        key,
        Some(crate::raw::strings::encode_spreadsheet_text(value)),
    ));
    Ok(())
}

fn style(changes: &mut Changes, e: Option<&BytesStart<'_>>, s: &Style) -> Result<()> {
    text(changes, e, "name", s.name.as_deref())?;
    flags(
        changes,
        e,
        &[
            ("showRowHeaders", s.show_row_headers, true),
            ("showColHeaders", s.show_col_headers, true),
            ("showRowStripes", s.show_row_stripes, false),
            ("showColStripes", s.show_col_stripes, false),
            ("showLastColumn", s.show_last_column, false),
        ],
    )
}

struct Output<'a> {
    xml: &'a [u8],
    bytes: Vec<u8>,
    cursor: usize,
}

impl Output<'_> {
    fn replace(&mut self, span: Range<usize>, replacement: &[u8]) -> Result<()> {
        let unchanged = self
            .xml
            .get(self.cursor..span.start)
            .ok_or_else(|| invalid("out-of-order pivot table elements"))?;
        self.bytes.extend_from_slice(unchanged);
        self.bytes.extend_from_slice(replacement);
        self.cursor = span.end;
        Ok(())
    }

    // The parent can be self-closing or have an already rewritten opening tag.
    fn insert(&mut self, parent: Range<usize>, at: usize, name: &str, child: &str) -> Result<()> {
        self.replace(at..at, &[])?;
        let empty = self.xml[parent].ends_with(b"/>");
        if empty {
            self.bytes.truncate(self.bytes.len() - 2);
            self.bytes.push(b'>');
        }
        self.bytes.extend_from_slice(child.as_bytes());
        if empty {
            self.bytes.extend_from_slice(b"</");
            self.bytes.extend_from_slice(name.as_bytes());
            self.bytes.push(b'>');
        }
        Ok(())
    }
}

#[derive(Default)]
struct Items {
    open: Range<usize>,
    count: usize,
    declared: Option<u32>,
    default: Option<Range<usize>>,
    last: usize,
}

fn prefix(name: &str) -> &str {
    name.rfind(':').map_or("", |i| &name[..=i])
}

impl Items {
    // [MS-OE376] 2.1.811 and [MS-OI29500] 2.1.783 require a default
    // item when defaultSubtotal is true, including its implicit default.
    fn finish(
        &self,
        out: &mut Output<'_>,
        close: Range<usize>,
        name: &str,
        enabled: bool,
    ) -> Result<bool> {
        let count = self.count - usize::from(self.default.is_some()) + usize::from(enabled);
        let move_last = enabled
            && self
                .default
                .as_ref()
                .is_some_and(|item| item.end != self.last);
        if self.default.is_some() == enabled
            && !move_last
            && self.declared.is_none_or(|n| n as usize == count)
        {
            return Ok(false);
        }
        if count == 0 {
            out.replace(self.open.start..close.end, &[])?;
            return Ok(true);
        }
        let opening = attrs(
            &out.xml[self.open.clone()],
            &[("count", Some(count.to_string()))],
        )?;
        out.replace(self.open.clone(), &opening)?;
        if let Some(span) = &self.default {
            if !enabled || move_last {
                out.replace(span.clone(), &[])?;
            }
            if move_last {
                out.replace(close.start..close.start, &out.xml[span.clone()])?;
            }
        } else if enabled {
            let item = format!(r#"<{}item t="default"/>"#, prefix(name));
            out.insert(self.open.clone(), close.start, name, &item)?;
        }
        Ok(true)
    }
}

fn rewrite(xml: &[u8], change: &Settings, outer_row: Option<u32>) -> Result<(Vec<u8>, bool)> {
    let compact = change.layout.map(|l| l == Layout::Compact);
    let outline = change.layout.map(|l| l != Layout::Tabular);
    let mut out = Output {
        xml,
        bytes: Vec::with_capacity(xml.len()),
        cursor: 0,
    };
    let mut grid_changed = false;
    let mut styled = false;
    let mut before = None;
    let mut root_prefix = "";
    let mut parent_name = "";
    let mut field_open = 0..0;
    let mut field = 0usize;
    let edit_fields =
        change.blank_rows.is_some() || change.layout.is_some() || change.subtotals.is_some();
    let mut row_found = false;
    let mut axis = false;
    let mut subtotal = None;
    let mut items = Items::default();
    let mut changes = Changes::new();
    let end = visit(xml, &mut |tag, element, span| {
        let Some(e) = element else {
            if let Some(enabled) = subtotal {
                match tag {
                    Tag::Item => {
                        items.last = span.end;
                        if let Some(item) = &mut items.default
                            && item.start == item.end
                        {
                            item.end = span.end;
                        }
                    },
                    Tag::Items => {
                        grid_changed |= items.finish(&mut out, span, parent_name, enabled)?
                    },
                    Tag::Field if enabled && items.open.is_empty() => {
                        let p = prefix(parent_name);
                        let child =
                            format!(r#"<{p}items count="1"><{p}item t="default"/></{p}items>"#);
                        out.insert(field_open.clone(), field_open.end, parent_name, &child)?;
                        grid_changed = true;
                    },
                    _ => {},
                }
            }
            return Ok(());
        };
        let name = || {
            std::str::from_utf8(&xml[span.start + 1..span.start + 1 + e.name().as_ref().len()])
                .map_err(malformed)
        };
        changes.clear();
        match tag {
            Tag::Alternate => return Err(invalid("ambiguous pivot settings")),
            Tag::Root => {
                root_prefix = prefix(name()?);
                // A compact report can omit outline and outlineData. Keep
                // that spelling when both compact flags are already effective.
                flags(
                    &mut changes,
                    Some(e),
                    &[("compact", compact, true), ("compactData", compact, true)],
                )?;
                let root_outline = if compact == Some(true) && changes.is_empty() {
                    None
                } else {
                    outline
                };
                text(
                    &mut changes,
                    Some(e),
                    "grandTotalCaption",
                    change.grand_total_caption.as_deref(),
                )?;
                flags(
                    &mut changes,
                    Some(e),
                    &[
                        ("rowGrandTotals", change.row_grand_totals, true),
                        ("colGrandTotals", change.col_grand_totals, true),
                        ("gridDropZones", change.layout.map(|_| false), false),
                        ("outline", root_outline, false),
                        ("outlineData", root_outline, false),
                    ],
                )?;
                grid_changed = !changes.is_empty();
                text(&mut changes, Some(e), "name", change.name.as_deref())?;
            },
            Tag::Field if edit_fields => {
                let outer = outer_row.map(|i| i as usize) == Some(field);
                field += 1;
                subtotal = None;
                let side = unqualified_attribute_value(e, b"axis", e.decoder())?;
                if !matches!(side.as_deref(), Some("axisRow" | "axisCol")) {
                    return Ok(());
                }
                axis = true;
                subtotal = change.subtotals;
                if subtotal.is_some() {
                    items = Items::default();
                    field_open = span.clone();
                    parent_name = name()?;
                }
                let blank = if outer && side.as_deref() == Some("axisRow") {
                    row_found = true;
                    change.blank_rows
                } else {
                    None
                };
                flags(
                    &mut changes,
                    Some(e),
                    &[
                        ("compact", compact, true),
                        ("outline", outline, true),
                        ("insertBlankRow", blank, false),
                        ("defaultSubtotal", subtotal, true),
                    ],
                )?;
                grid_changed |= !changes.is_empty();
            },
            Tag::Items if subtotal.is_some() => {
                if !items.open.is_empty() {
                    return Err(invalid("duplicate pivot field items"));
                }
                parent_name = name()?;
                items.open = span;
                items.declared = optional_u32(e, b"count", e.decoder(), "item count")?;
                return Ok(());
            },
            Tag::Item if subtotal.is_some() => {
                items.count += 1;
                if unqualified_attribute_value(e, b"t", e.decoder())?.as_deref() == Some("default")
                    && items.default.replace(span.start..span.start).is_some()
                {
                    return Err(invalid("duplicate default pivot item"));
                }
                return Ok(());
            },
            Tag::Style => {
                if styled || before.is_some() {
                    return Err(invalid("duplicate or misplaced pivot style"));
                }
                styled = true;
                style(&mut changes, Some(e), &change.style)?;
            },
            // ECMA-376 Part 1 §18.10.1.73 places pivotTableStyleInfo
            // before filters, hierarchy usage and the extension list.
            Tag::Tail if !styled => {
                before.get_or_insert(span.start);
                return Ok(());
            },
            _ => return Ok(()),
        }
        if !changes.is_empty() {
            let tag = attrs(&xml[span.clone()], &changes)?;
            out.replace(span, &tag)?;
        }
        Ok(())
    })?;
    if !row_found && change.blank_rows.is_some() {
        return Err(invalid("blank rows require a row field"));
    }
    if !axis && change.subtotals.is_some() {
        return Err(invalid("pivot has no matching axis field"));
    }
    if !styled {
        changes.clear();
        style(&mut changes, None, &change.style)?;
        if !changes.is_empty() {
            let at = before.unwrap_or(end);
            let tag = attrs(
                format!("<{root_prefix}pivotTableStyleInfo/>").as_bytes(),
                &changes,
            )?;
            out.replace(at..at, &tag)?;
        }
    }
    out.bytes.extend_from_slice(&xml[out.cursor..]);
    Ok((out.bytes, grid_changed))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn inserts_prefixed_style_before_filters_and_preserves_extensions() {
        let xml = br#"<s:pivotTableDefinition xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:x="urn:other"><s:filters/><s:extLst><x:pivotTableStyleInfo name="Other"/></s:extLst></s:pivotTableDefinition>"#;
        let settings = Settings {
            style: Style {
                name: Some("A & B".into()),
                ..Style::default()
            },
            ..Settings::default()
        };
        let edited = rewrite(xml, &settings, None).unwrap().0;
        let expected = std::str::from_utf8(xml).unwrap().replace(
            "<s:filters/>",
            r#"<s:pivotTableStyleInfo name="A &amp; B"/><s:filters/>"#,
        );
        assert_eq!(edited, expected.as_bytes());
        assert_eq!(rewrite(&edited, &settings, None).unwrap().0, edited);
    }

    #[test]
    fn subtotal_splices_preserve_prefixed_fields_and_non_default_items() {
        let xml=br#"<p:pivotTableDefinition xmlns:p="http://purl.oclc.org/ooxml/spreadsheetml/main"><p:pivotFields><p:pivotField axis="axisRow"><p:items count="2"><p:item x="0"/><p:item t="default"></p:item></p:items></p:pivotField><p:pivotField axis="axisCol" defaultSubtotal="0"/></p:pivotFields></p:pivotTableDefinition>"#;
        let edit = |bytes: &[u8], on| {
            rewrite(
                bytes,
                &Settings {
                    subtotals: Some(on),
                    ..Settings::default()
                },
                Some(0),
            )
            .unwrap()
            .0
        };
        let off = edit(xml, false);
        assert!(
            std::str::from_utf8(&off)
                .unwrap()
                .contains(r#"<p:items count="1"><p:item x="0"/></p:items>"#)
        );
        let on = edit(&off, true);
        let text = std::str::from_utf8(&on).unwrap();
        assert!(
            text.contains(r#"<p:items count="2"><p:item x="0"/><p:item t="default"/></p:items>"#)
        );
        assert!(
            text.contains(r#"<p:items count="1"><p:item t="default"/></p:items></p:pivotField>"#)
        );
        assert_eq!(edit(&on, true), on);
    }

    #[test]
    fn implicit_layout_and_style_defaults_are_noops() {
        let xml=br#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><pivotFields><pivotField axis="axisRow"/></pivotFields></pivotTableDefinition>"#;
        let change = Settings {
            layout: Some(Layout::Compact),
            blank_rows: Some(false),
            style: Style {
                show_col_stripes: Some(false),
                ..Style::default()
            },
            ..Settings::default()
        };
        let (result, refresh) = rewrite(xml, &change, Some(0)).unwrap();
        assert!(!refresh);
        assert_eq!(result, xml);
    }
}
