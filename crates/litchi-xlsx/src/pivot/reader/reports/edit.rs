//! Checked presentation edits of a single existing worksheet pivot.

use super::super::validation::{optional_bool, optional_u32};
use super::{Axes, Layout, Settings, Style, Tag, cache_name, optional_xstring, table_names, visit};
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
        apply(&mut stage, sheet, index, change, true)?;
        Ok(Commit::new(stage.commit()?))
    }
}

/// Stage the new settings. `stale` tells that the saved cells keep the old
/// ones, so that the application has to refresh the report.
pub(crate) fn apply(
    stage: &mut Staged,
    sheet: usize,
    index: usize,
    change: &Settings,
    stale: bool,
) -> Result<()> {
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
    let axes = Axes::new(&parsed);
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
    let (output, grid_changed) = rewrite(xml, change, &axes)?;
    validate_xml_limits(&output, limits)?;
    // The saved worksheet and rowItems/colItems are refreshed together
    // by the spreadsheet application. The field items must be valid now.
    if grid_changed && stale {
        let cache = cache_name(part.rels()).ok_or_else(|| invalid("missing pivot cache"))?;
        let bytes = refresh(pkg, &cache, table.cache_id)?;
        validate_xml_limits(&bytes, limits)?;
        stage.replace_blob(&cache, bytes)?;
    }
    stage.replace_blob(uri, output)?;
    Ok(())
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
    let unavailable = || {
        crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedProperty,
            "layout",
            "pivot layout requires a refreshable local worksheet range",
        )
    };
    if !definition.worksheet
        || !definition.enable_refresh
        || definition.linked
        || definition.source_name.is_some()
        || !catalog
            .sheets
            .iter()
            .any(|s| Some(&s.name) == definition.source_worksheet.as_ref())
    {
        return Err(unavailable());
    }
    let range = definition.source_ref.as_deref().ok_or_else(unavailable)?;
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

// [MS-XLSX] defines the pivotField extension.
const FIELD_URI: &str = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}";
const LABELS: &str = r#"<x14:pivotField xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" fillDownLabels="1"/>"#;

fn label_extension(p: &str) -> String {
    format!(r#"<{p}ext uri="{FIELD_URI}">{LABELS}</{p}ext>"#)
}

/// Which fields get or lose repeated labels.
#[derive(Clone, Copy)]
enum Labels {
    Off,
    Outer,
    All,
}

// Check before editing the root so an equal write preserves even an
// older updatedVersion. A partial selection is not an equal write. Turning
// it on keeps the labels that already repeat, so it marks every field.
fn label_change(xml: &[u8], change: &Settings, axes: &Axes) -> Result<Option<Labels>> {
    let Some(value) = change.repeat_labels else {
        return Ok(None);
    };
    let mut repeated = Vec::new();
    let mut fields = 0;
    visit(xml, &mut |tag, e, _| {
        let Some(e) = e else { return Ok(()) };
        match tag {
            Tag::Field => fields += 1,
            Tag::Labels
                if optional_bool(e, b"fillDownLabels", e.decoder(), "fillDownLabels")?
                    == Some(true) =>
            {
                repeated.push(fields - 1);
            },
            _ => {},
        }
        Ok(())
    })?;
    let (present, _) = axes.repeated(&repeated);
    Ok((present != Some(value)).then_some(match present {
        _ if !value => Labels::Off,
        Some(_) if !change.repeat_inner => Labels::Outer,
        _ => Labels::All,
    }))
}

pub(crate) fn rewrite(xml: &[u8], change: &Settings, axes: &Axes) -> Result<(Vec<u8>, bool)> {
    let outer = axes.outer;
    let relabel = label_change(xml, change, axes)?;
    let repeat_labels = relabel.map(|labels| !matches!(labels, Labels::Off));
    let mut compact = change.layout.map(|l| l == Layout::Compact);
    let mut outline = change
        .layout
        .map(|l| matches!(l, Layout::Compact | Layout::Outline));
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
    let mut field_open: Range<usize> = 0..0;
    let mut field = 0usize;
    let subtotals = change.subtotals.is_some() || change.default_subtotal.is_some();
    let edit_fields = change.blank_rows.is_some()
        || change.layout.is_some()
        || subtotals
        || repeat_labels.is_some();
    let mut repeat = None;
    let mut extensions: Option<(Range<usize>, &str)> = None;
    let mut field_extension: Option<(Range<usize>, &str)> = None;
    let mut seen_extension = false;
    let mut labels = false;
    let mut field_name = "";
    let mut row_found = false;
    let mut outer_found = false;
    let mut axis = false;
    let mut subtotal = None;
    let mut items = Items::default();
    let mut changes = Changes::new();
    let end = visit(xml, &mut |tag, element, span| {
        if ((tag == Tag::Field && element.is_none())
            || (tag == Tag::Extensions && element.is_some()))
            && subtotal == Some(true)
            && items.open.is_empty()
        {
            let p = prefix(field_name);
            let mut child = format!(r#"<{p}items count="1"><{p}item t="default"/></{p}items>"#);
            if repeat == Some(true) && xml[field_open.clone()].ends_with(b"/>") {
                let ext = label_extension(p);
                child.push_str(&format!("<{p}extLst>{ext}</{p}extLst>"));
                labels = true;
            }
            out.insert(field_open.clone(), field_open.end, field_name, &child)?;
            subtotal = None;
            grid_changed = true;
        }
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
                        grid_changed |=
                            items.finish(&mut out, span.clone(), parent_name, enabled)?
                    },
                    _ => {},
                }
            }
            let add_labels = repeat == Some(true) && !labels;
            if tag == Tag::Extension
                && let Some((open, name)) = field_extension.take()
                && add_labels
            {
                if !xml[open.end..span.start].trim_ascii().is_empty() {
                    return Err(invalid("unexpected content in extended pivot field"));
                }
                out.insert(open, span.start, name, LABELS)?;
                labels = true;
                grid_changed = true;
            }
            if tag == Tag::Extensions && add_labels {
                let (open, name) = extensions
                    .clone()
                    .ok_or_else(|| invalid("missing pivot extensions"))?;
                out.insert(open, span.start, name, &label_extension(prefix(name)))?;
                labels = true;
                grid_changed = true;
            }
            if tag == Tag::Field && add_labels {
                let p = prefix(field_name);
                let ext = label_extension(p);
                let child = format!("<{p}extLst>{ext}</{p}extLst>");
                out.insert(field_open.clone(), span.start, field_name, &child)?;
                grid_changed = true;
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
                if change.layout == Some(Layout::Classic)
                    && optional_bool(e, b"gridDropZones", e.decoder(), "gridDropZones")?
                        == Some(true)
                {
                    compact = None;
                    outline = None;
                }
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
                        ("mergeItem", change.merge_labels, false),
                        ("rowGrandTotals", change.row_grand_totals, true),
                        ("colGrandTotals", change.col_grand_totals, true),
                        (
                            "gridDropZones",
                            change.layout.map(|l| l == Layout::Classic),
                            false,
                        ),
                        ("outline", root_outline, false),
                        ("outlineData", root_outline, false),
                    ],
                )?;
                // Excel 2010 (xlPivotTableVersion14 = 4) introduced the
                // x14:pivotField fillDownLabels attribute [MS-XLSX] 2.6.31.
                if repeat_labels == Some(true)
                    && optional_u32(e, b"updatedVersion", e.decoder(), "updatedVersion")?
                        .unwrap_or(0)
                        < 4
                {
                    changes.push(("updatedVersion", Some("4".into())));
                }
                grid_changed = !changes.is_empty();
                text(&mut changes, Some(e), "name", change.name.as_deref())?;
            },
            Tag::Field if edit_fields => {
                let index = Some(field as u32);
                field += 1;
                subtotal = None;
                repeat = None;
                let side = unqualified_attribute_value(e, b"axis", e.decoder())?;
                let row = side.as_deref() == Some("axisRow");
                let placed = row || side.as_deref() == Some("axisCol");
                let first = placed && outer[usize::from(!row)] == index;
                axis |= placed;
                outer_found |= first;
                if placed {
                    subtotal = change
                        .default_subtotal
                        .or(change.subtotals.filter(|_| first));
                }
                repeat = match relabel {
                    Some(Labels::Outer) if !first => None,
                    _ => repeat_labels,
                };
                if subtotal.is_some() || repeat.is_some() {
                    items = Items::default();
                    field_open = span.clone();
                    field_name = name()?;
                    extensions = None;
                    field_extension = None;
                    seen_extension = false;
                    labels = false;
                }
                if !placed {
                    return Ok(());
                }
                let blank = if first && row {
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
            Tag::Extensions if repeat.is_some() => {
                if extensions.replace((span.clone(), name()?)).is_some() {
                    return Err(invalid("duplicate pivot field extension list"));
                }
                return Ok(());
            },
            Tag::Extension if repeat.is_some() => {
                if unqualified_attribute_value(e, b"uri", e.decoder())?
                    .is_some_and(|uri| uri.eq_ignore_ascii_case(FIELD_URI))
                {
                    super::super::validation::mark_once(
                        &mut seen_extension,
                        "extended pivot field",
                    )?;
                    field_extension = Some((span.clone(), name()?));
                }
                return Ok(());
            },
            Tag::Labels if repeat.is_some() => {
                if field_extension.is_none() || labels {
                    return Err(invalid("ambiguous extended pivot field"));
                }
                labels = true;
                flags(&mut changes, Some(e), &[("fillDownLabels", repeat, false)])?;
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
            Tag::Tail | Tag::Filters if !styled => {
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
    if !row_found && change.blank_rows == Some(true) {
        return Err(invalid("blank rows require a row field"));
    }
    if (!axis && subtotals) || (!outer_found && repeat_labels == Some(true)) {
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

    fn axes(outer: [Option<u32>; 2]) -> Axes {
        Axes {
            outer,
            parents: Vec::new(),
            fields: outer.into_iter().flatten().collect(),
        }
    }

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
        let edited = rewrite(xml, &settings, &axes([None; 2])).unwrap().0;
        let expected = std::str::from_utf8(xml).unwrap().replace(
            "<s:filters/>",
            r#"<s:pivotTableStyleInfo name="A &amp; B"/><s:filters/>"#,
        );
        assert_eq!(edited, expected.as_bytes());
        assert_eq!(
            rewrite(&edited, &settings, &axes([None; 2])).unwrap().0,
            edited
        );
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
                &axes([Some(0), Some(1)]),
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
    fn repeat_labels_preserve_other_extensions_and_prefixed_fields() {
        let xml = br#"<s:pivotTableDefinition xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" updatedVersion="2"><s:pivotFields><s:pivotField axis="axisRow"><s:extLst><s:ext uri="other"><keep/></s:ext></s:extLst></s:pivotField><s:pivotField axis="axisCol"/></s:pivotFields></s:pivotTableDefinition>"#;
        let change = Settings {
            repeat_labels: Some(true),
            subtotals: Some(true),
            ..Settings::default()
        };
        let (output, refresh) = rewrite(xml, &change, &axes([Some(0), Some(1)])).unwrap();
        assert!(refresh);
        let text = std::str::from_utf8(&output).unwrap();
        assert!(text.contains(r#"updatedVersion="4""#));
        assert!(text.contains(r#"<s:ext uri="other"><keep/></s:ext><s:ext "#));
        assert_eq!(text.matches("</s:items><s:extLst>").count(), 2);
        assert_eq!(text.matches(FIELD_URI).count(), 2);
        assert_eq!(
            rewrite(&output, &change, &axes([Some(0), Some(1)])).unwrap(),
            (output, false)
        );
    }

    #[test]
    fn empty_field_extension_accepts_labels_without_a_second_extension() {
        for ending in ["/>", "> </s:ext>"] {
            let xml = format!(
                r#"<s:pivotTableDefinition xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" updatedVersion="2"><s:pivotFields><s:pivotField axis="axisRow"><s:extLst><s:ext uri="{FIELD_URI}"{ending}</s:extLst></s:pivotField></s:pivotFields></s:pivotTableDefinition>"#
            );
            let change = Settings {
                repeat_labels: Some(true),
                ..Settings::default()
            };
            let (output, refresh) =
                rewrite(xml.as_bytes(), &change, &axes([Some(0), None])).unwrap();
            assert!(refresh);
            let text = std::str::from_utf8(&output).unwrap();
            assert!(text.contains(LABELS));
            assert_eq!(text.matches(FIELD_URI).count(), 1);
            assert!(text.contains(r#"updatedVersion="4""#));
            let older = text.replace(r#"updatedVersion="4""#, r#"updatedVersion="2""#);
            let (unchanged, refresh) =
                rewrite(older.as_bytes(), &change, &axes([Some(0), None])).unwrap();
            assert!(!refresh);
            assert_eq!(unchanged, older.as_bytes());
        }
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
        let (result, refresh) = rewrite(xml, &change, &axes([Some(0), None])).unwrap();
        assert!(!refresh);
        assert_eq!(result, xml);
    }
}
