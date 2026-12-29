//! Worksheet PivotTable reports. Resolve the view and cache definition only
//! when enumerating pivots. Saved cache records and worksheet cells stay lazy.

use super::super::styles::Style;
use super::codec::optional_xstring;
use super::model::PivotTableParser;
use crate::error::{Result, invalid, malformed};
use crate::raw::namespace::is_spreadsheetml_name;
use crate::source_limits::validate_xml_limits;
use crate::workbook::worksheet::related_names;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, PackURI, Relationships, SourceBackedPackage, SourceLimits};
use litchi_sheet::pivot::read::LabelBudget;
use litchi_sheet::pivot::{Caption, Display, LABELS, Order};
use quick_xml::{NsReader, events::Event, name::ResolveResult};

mod edit;
pub(crate) use edit::{apply, rewrite};

pub use litchi_sheet::pivot::{Layout, Report, Settings};

pub(crate) fn table_names(rels: &Relationships) -> Result<Vec<PackURI>> {
    related_names(rels, &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE])
}

pub(crate) fn cache_name(rels: &Relationships) -> Option<PackURI> {
    let mut links = rels.iter().filter(|r| {
        matches!(
            r.reltype(),
            rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
        )
    });
    let link = links.next()?;
    if link.is_external() || links.next().is_some() {
        return None;
    }
    link.target_partname().ok()
}

// Probe only the definition. Plain pivots and sheets with multiple
// reports keep their saved cells without opening the cache.
pub(crate) fn candidate(xml: &[u8], sheet: &Relationships) -> bool {
    static MARKERS: &[&[u8]] = &[
        b"sortType",
        b"showDataAs",
        b"filters",
        b"insertBlankRow",
        b"fillDownLabels",
        b"mergeItem=\"1",
        b"mergeItem=\"true",
        b"mergeItem='1",
        b"mergeItem='true",
    ];
    xml.len() <= 1024 * 1024
        && (sheet
            .iter()
            .any(|r| r.reltype() == crate::slicer_cache::views::SLICERS_RELATIONSHIP_TYPE)
            || MARKERS
                .iter()
                .any(|needle| memchr::memmem::find(xml, needle).is_some()))
        && crate::pivot::edit::replayable(xml)
}

pub(crate) fn eager(
    package: &OpcPackage,
    uri: &PackURI,
    name: &str,
    labels: &LabelBudget,
) -> Result<Report> {
    let part = package.get_part(uri)?;
    let cache = cache_name(part.rels())
        .and_then(|uri| package.get_part(&uri).ok())
        .filter(|p| p.content_type() == ct::SML_PIVOT_CACHE_DEFINITION);
    read(
        name,
        part.content_type(),
        part.blob(),
        cache.map(|c| c.blob()),
        package.read_limits(),
        labels,
    )
}

pub(crate) fn source(
    package: &SourceBackedPackage,
    uri: &PackURI,
    name: &str,
    labels: &LabelBudget,
) -> Result<Report> {
    source_report(package, uri, name, labels, None)?.ok_or_else(|| invalid("missing pivot table"))
}

pub(crate) fn source_report(
    package: &SourceBackedPackage,
    uri: &PackURI,
    name: &str,
    labels: &LabelBudget,
    replay: Option<&Relationships>,
) -> Result<Option<Report>> {
    let part = package.part(uri)?;
    let data = part.data()?;
    if replay.is_some_and(|sheet| !candidate(data.as_bytes(), sheet)) {
        return Ok(None);
    }
    let cache = cache_name(part.rels())
        .and_then(|uri| package.part(&uri).ok())
        .filter(|p| p.content_type() == ct::SML_PIVOT_CACHE_DEFINITION)
        .map(|c| c.data())
        .transpose();
    let cache = match cache {
        Ok(cache) => cache,
        Err(litchi_opc::OpcError::ZipError(_)) => {
            let parser = checked_view(
                name,
                part.content_type(),
                data.as_bytes(),
                package.read_limits(),
            )?;
            return Ok(Some(Report {
                table: parser.binding(),
                ..Report::default()
            }));
        },
        Err(error) => return Err(error.into()),
    };
    read(
        name,
        part.content_type(),
        data.as_bytes(),
        cache.as_ref().map(|c| c.as_bytes()),
        package.read_limits(),
        labels,
    )
    .map(Some)
}

fn checked_view(
    sheet: &str,
    content_type: &str,
    xml: &[u8],
    limits: SourceLimits,
) -> Result<PivotTableParser> {
    if content_type != ct::SML_PIVOT_TABLE {
        return Err(invalid("unexpected pivot table content type"));
    }
    validate_xml_limits(xml, limits)?;
    parse(xml, sheet)
}

fn read(
    sheet: &str,
    content_type: &str,
    xml: &[u8],
    cache: Option<&[u8]>,
    limits: SourceLimits,
    labels: &LabelBudget,
) -> Result<Report> {
    // Some producers omit the definition or use an unsupported cache type.
    // Keep the independently readable table in those cases.
    let mut parser = checked_view(sheet, content_type, xml, limits)?;
    let axes = Axes::new(&parser);
    let mut cache = if let Some(bytes) = cache {
        validate_xml_limits(bytes, limits)?;
        cache_metadata(bytes).ok()
    } else {
        None
    };
    if let Some(c) = &mut cache
        && parser.field_names.len() == c.fields.len()
    {
        parser.field_names = std::mem::take(&mut c.fields);
    }
    if !parser.admit(labels) {
        return Ok(Report {
            table: parser.binding(),
            ..Report::default()
        });
    }
    let mut table = parser.build()?;
    let custom_items = cache.as_ref().is_none_or(|c| c.groups);
    let refresh_on_load = cache.map(|c| {
        if c.worksheet && !c.linked {
            table.source_ref = c.source_ref;
            table.source_sheet = c.source_worksheet;
            table.source_name = c.source_name;
        }
        c.refresh_on_load
    });
    let mut report = Report {
        table,
        refresh_on_load,
        displays_known: true,
        custom_items,
        ..Default::default()
    };
    inspect(&mut report, xml, &axes)?;
    Ok(report)
}

// Occupancy depends only on the view. Expanding its labels or opening the
// cache can turn a large neighbour into an obstacle anywhere on the sheet.
pub(crate) fn extent(xml: &[u8]) -> Result<(String, u32)> {
    let view = parse(xml, "")?;
    Ok((view.location_ref, view.filter_indexes.len() as u32))
}

fn parse(xml: &[u8], sheet: &str) -> Result<PivotTableParser> {
    PivotTableParser::parse(std::str::from_utf8(xml).map_err(malformed)?, sheet)?
        .ok_or_else(|| invalid("missing pivotTableDefinition"))
}

// Keep extension lookalikes out of both the read and write paths.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Tag {
    Cache,
    CacheSource,
    WorksheetSource,
    Consolidation,
    RangeSets,
    RangeSet,
    CacheFields,
    CacheField,
    Group,
    Pages,
    Page,
    Location,
    Root,
    Style,
    Fields,
    Field,
    Items,
    Item,
    DataFields,
    DataField,
    Extensions,
    Extension,
    Labels,
    Tail,
    SortScope,
    Filters,
    Filter,
    AutoFilter,
    FilterColumn,
    Top,
    Alternate,
    Other,
}

type Visitor<'a> = dyn FnMut(Tag, Option<&quick_xml::events::BytesStart<'_>>, std::ops::Range<usize>) -> Result<()>
    + 'a;
/// Visit opening tags and the ends of fields, items and extensions for splices.
/// A self-closing element ends immediately after its tag with an empty span.
fn visit(xml: &[u8], visitor: &mut Visitor<'_>) -> Result<usize> {
    use Tag::*;
    const X14: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    let offset = crate::pivot::edit::mark(xml);
    let mut reader = NsReader::from_reader(&xml[offset..]);
    let mut stack = Vec::new();
    loop {
        let start = offset + reader.buffer_position() as usize;
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        let push = matches!(event, Event::Start(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let parent = stack.last().copied();
                let tag = if is_spreadsheetml_name(&ns, e.name(), local.as_ref()) {
                    match (parent, local.as_ref()) {
                        (None, b"pivotCacheDefinition") => Cache,
                        (Some(Cache), b"cacheSource") => CacheSource,
                        (Some(CacheSource), b"worksheetSource") => WorksheetSource,
                        (Some(CacheSource), b"consolidation") => Consolidation,
                        (Some(Consolidation), b"rangeSets") => RangeSets,
                        (Some(RangeSets), b"rangeSet") => RangeSet,
                        (Some(Cache), b"cacheFields") => CacheFields,
                        (Some(CacheFields), b"cacheField") => CacheField,
                        (Some(CacheField), b"fieldGroup") => Group,
                        (None, b"pivotTableDefinition") => Root,
                        (Some(Root), b"location") => Location,
                        (Some(Root), b"pageFields") => Pages,
                        (Some(Pages), b"pageField") => Page,
                        (Some(Root), b"pivotTableStyleInfo") => Style,
                        (Some(Root), b"pivotFields") => Fields,
                        (Some(Fields), b"pivotField") => Field,
                        (Some(Field), b"autoSortScope") => SortScope,
                        (Some(Root), b"filters") => Filters,
                        (Some(Filters), b"filter") => Filter,
                        (Some(Filter), b"autoFilter") => AutoFilter,
                        (Some(AutoFilter), b"filterColumn") => FilterColumn,
                        (Some(FilterColumn), b"top10") => Top,
                        (Some(Field), b"items") => Items,
                        (Some(Items), b"item") => Item,
                        (Some(Root), b"dataFields") => DataFields,
                        (Some(DataFields), b"dataField") => DataField,
                        (Some(Field), b"extLst") => Extensions,
                        (Some(Extensions), b"ext") => Extension,
                        (
                            Some(Root),
                            b"rowHierarchiesUsage" | b"colHierarchiesUsage" | b"extLst",
                        ) => Tail,
                        _ => Other,
                    }
                } else if local.as_ref() == b"AlternateContent"
                    && matches!(
                        parent,
                        Some(
                            Root | Fields
                                | Field
                                | Items
                                | Cache
                                | CacheSource
                                | Consolidation
                                | RangeSets
                        )
                    )
                {
                    Alternate
                } else if parent == Some(Extension)
                    && local.as_ref() == b"pivotField"
                    && matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == X14)
                {
                    Labels
                } else {
                    Other
                };
                let end = offset + reader.buffer_position() as usize;
                visitor(tag, Some(&e), start..end)?;
                if push {
                    stack.push(tag);
                } else if matches!(tag, Field | Item | Items | Extensions | Extension) {
                    visitor(tag, None, end..end)?;
                }
            },
            Event::End(_) => match stack.pop() {
                Some(Root | Cache) => return Ok(start),
                Some(tag @ (Field | Item | Items | Extensions | Extension)) => {
                    visitor(tag, None, start..offset + reader.buffer_position() as usize)?
                },
                _ => {},
            },
            Event::Eof => return Err(invalid("missing pivot table end tag")),
            _ => {},
        }
    }
}

// Keep only the field names and source. The full cache reader also
// materializes every shared item, which a report never needs.
#[derive(Default)]
pub(crate) struct Cache {
    groups: bool,
    root: usize,
    fields: Vec<String>,
    refresh_on_load: bool,
    enable_refresh: bool,
    worksheet: bool,
    linked: bool,
    pub(crate) source_ref: Option<String>,
    pub(crate) source_worksheet: Option<String>,
    pub(crate) source_name: Option<String>,
}

impl Cache {
    fn read_source(&mut self, e: &quick_xml::events::BytesStart<'_>) -> Result<()> {
        let decoder = e.decoder();
        self.linked = false;
        for attr in e.checked_attributes() {
            let attr = attr.map_err(malformed)?;
            if attr.key.local_name().as_ref() == b"id" {
                self.linked = true;
            }
        }
        self.source_ref = unqualified_attribute_value(e, b"ref", decoder)?;
        self.source_name = optional_xstring(e, b"name", decoder)?;
        self.source_worksheet = optional_xstring(e, b"sheet", decoder)?;
        Ok(())
    }
}

// The grid needs each consolidation range but no field names or cache records.
pub(crate) fn cache_sources(xml: &[u8], check: &mut dyn FnMut(&Cache) -> Result<()>) -> Result<()> {
    let mut cache = Cache::default();
    let mut kind = None;
    let mut seen = false;
    visit(xml, &mut |tag, e, _| {
        let Some(e) = e else { return Ok(()) };
        let bad = || invalid("ambiguous pivot cache source");
        match tag {
            Tag::Alternate => return Err(bad()),
            Tag::CacheSource => {
                if kind.is_some() {
                    return Err(bad());
                }
                kind = Some(
                    match unqualified_attribute_value(e, b"type", e.decoder())?.as_deref() {
                        Some("external" | "scenario") => {
                            seen = true;
                            Tag::Other
                        },
                        Some("consolidation") => Tag::RangeSet,
                        Some("worksheet") => Tag::WorksheetSource,
                        _ => return Err(bad()),
                    },
                );
            },
            Tag::WorksheetSource | Tag::RangeSet => {
                if kind != Some(tag) || seen && tag == Tag::WorksheetSource {
                    return Err(bad());
                }
                seen = true;
                cache.read_source(e)?;
                if !cache.linked {
                    check(&cache)?;
                }
            },
            _ => {},
        }
        Ok(())
    })?;
    if !seen {
        return Err(invalid("missing pivot cache source"));
    }
    Ok(())
}

fn cache_metadata(xml: &[u8]) -> Result<Cache> {
    use super::validation::{mark_once, optional_bool};
    let mut cache = Cache::default();
    let mut source = false;
    let mut worksheet = false;
    visit(xml, &mut |tag, e, span| {
        let Some(e) = e else { return Ok(()) };
        let decoder = e.decoder();
        match tag {
            Tag::Alternate => return Err(invalid("ambiguous pivot cache source")),
            Tag::Cache => {
                cache.root = span.start;
                cache.refresh_on_load =
                    optional_bool(e, b"refreshOnLoad", decoder, "refreshOnLoad")?.unwrap_or(false);
                cache.enable_refresh =
                    optional_bool(e, b"enableRefresh", decoder, "enableRefresh")?.unwrap_or(true);
            },
            Tag::CacheSource => {
                mark_once(&mut source, "cacheSource")?;
                cache.worksheet = unqualified_attribute_value(e, b"type", decoder)?.as_deref()
                    == Some("worksheet");
                cache.enable_refresh &=
                    unqualified_attribute_value(e, b"connectionId", decoder)?.is_none();
            },
            Tag::WorksheetSource => {
                mark_once(&mut worksheet, "worksheetSource")?;
                cache.read_source(e)?;
            },
            Tag::Group => cache.groups = true,
            Tag::CacheField => cache.fields.push(
                optional_xstring(e, b"name", decoder)?
                    .ok_or_else(|| invalid("missing cache field name"))?,
            ),
            _ => {},
        }
        Ok(())
    })?;
    if !source {
        return Err(invalid("missing pivot cache source"));
    }
    Ok(cache)
}

// The report projection tolerates absent or unrecognized optional values.
// Keep one decoding path for all the attributes visited by the projection.
#[inline(never)]
pub(crate) fn attribute(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    unqualified_attribute_value(e, key, e.decoder())
        .ok()
        .flatten()
}

#[inline(never)]
fn boolean(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<bool> {
    match attribute(e, key).as_deref() {
        Some("1" | "true") => Some(true),
        Some("0" | "false") => Some(false),
        _ => None,
    }
}

#[inline(never)]
fn caption(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    optional_xstring(e, key, e.decoder()).ok().flatten()
}

/// The axis fields whose labels can repeat.
pub(crate) struct Axes {
    /// The first row and the first column field.
    pub(crate) outer: [Option<u32>; 2],
    /// Fields with another level below them, which leaves empty label cells.
    pub(crate) parents: Vec<u32>,
    pub(crate) fields: Vec<u32>,
}

impl Axes {
    fn new(view: &PivotTableParser) -> Self {
        use super::super::PivotAxis;
        let mut parents = Vec::new();
        for (axis, fields) in [
            (PivotAxis::Row, &view.row_indexes),
            (PivotAxis::Column, &view.column_indexes),
        ] {
            // The names of several measures are a level of their own.
            let below = view
                .data_layout
                .as_ref()
                .is_some_and(|(side, at)| *side == axis && *at >= fields.len());
            let n = fields.len().saturating_sub(usize::from(!below));
            parents.extend_from_slice(&fields[..n]);
        }
        Self {
            outer: [
                view.row_indexes.first().copied(),
                view.column_indexes.first().copied(),
            ],
            parents,
            fields: [view.row_indexes.as_slice(), &view.column_indexes].concat(),
        }
    }

    /// The setting that the fields with repeated labels amount to, and
    /// whether it includes inner fields. Excel's "Repeat All Item Labels"
    /// marks every field. Other choices of single fields have no setting.
    fn repeated(&self, marked: &[u32]) -> (Option<bool>, bool) {
        let outer = |field: u32| self.outer[0] == Some(field) || self.outer[1] == Some(field);
        let (mut all, mut first) = (true, true);
        for &field in &self.parents {
            let on = holds(marked, field);
            all &= on;
            first &= on == outer(field);
        }
        let (mut any, mut inner) = (false, false);
        for &field in marked {
            any |= holds(&self.fields, field);
            inner |= !outer(field);
        }
        if any {
            ((all || first).then_some(true), all && inner)
        } else {
            (Some(false), false)
        }
    }
}

// The lists are short, so one plain search serves all callers.
#[inline(never)]
fn holds(fields: &[u32], field: u32) -> bool {
    fields.contains(&field)
}

fn inspect(report: &mut Report, xml: &[u8], axes: &Axes) -> Result<()> {
    use super::super::SortType;
    let s = &mut report.settings;
    s.name = Some(report.table.name.clone());
    let [row, col] = axes.outer;
    let mut repeated = Vec::new();
    let mut field = 0;
    let mut names = report.table.field_names.iter().enumerate();
    let mut field_name = None;
    let mut collapsed = false;
    let mut axis = false;
    let mut custom = true;
    let mut count = false;
    let mut by_value = false;
    let mut subtotal = None;
    let mut filters = 0;
    visit(xml, &mut |tag, e, _| {
        let Some(e) = e else { return Ok(()) };
        let attr = |key: &[u8]| attribute(e, key);
        let flag = |key: &[u8]| boolean(e, key);
        let text = |key: &[u8]| caption(e, key);
        match tag {
            Tag::Root => {
                report.custom_items |= flag(b"pageOverThenDown") == Some(true)
                    || attr(b"pageWrap").is_some_and(|v| v != "0")
                    || flag(b"showDrill") == Some(false);
                custom = flag(b"customListSort").unwrap_or(true);
                s.merge_labels = flag(b"mergeItem");
                s.row_grand_totals = flag(b"rowGrandTotals");
                s.col_grand_totals = flag(b"colGrandTotals");
                s.grand_total_caption = text(b"grandTotalCaption");
                s.layout = Some(if flag(b"gridDropZones") == Some(true) {
                    Layout::Classic
                } else if flag(b"compact").unwrap_or(true) {
                    Layout::Compact
                } else if flag(b"outline") == Some(true) {
                    Layout::Outline
                } else {
                    Layout::Tabular
                });
                report.data_on_rows = flag(b"dataOnRows").unwrap_or(matches!(
                    report.table.data_layout,
                    Some((super::super::PivotAxis::Row, _))
                ));
                report.data_caption = text(b"dataCaption").unwrap_or_default();
            },
            Tag::Style => {
                s.style = Style {
                    name: text(b"name"),
                    show_row_headers: flag(b"showRowHeaders"),
                    show_col_headers: flag(b"showColHeaders"),
                    show_row_stripes: flag(b"showRowStripes"),
                    show_col_stripes: flag(b"showColStripes"),
                    show_last_column: flag(b"showLastColumn"),
                };
            },
            Tag::Field => {
                let (index, name) = names.next().ok_or_else(|| invalid("missing pivot field"))?;
                field = index as u32;
                field_name = Some(name);
                collapsed = false;
                axis = matches!(attr(b"axis").as_deref(), Some("axisRow" | "axisCol"));
                if axis {
                    let current = flag(b"defaultSubtotal").unwrap_or(true);
                    report.custom_items |=
                        subtotal.replace(current).is_some_and(|old| old != current);
                    report.axis_as_data_field |= flag(b"dataField") == Some(true);
                    if row.or(col) == Some(field) {
                        s.subtotals = Some(current);
                    }
                    if row == Some(field) {
                        s.blank_rows = flag(b"insertBlankRow");
                    }
                    if let Some(direction) = attr(b"sortType")
                        .map(|v| SortType::parse_str(&v))
                        .filter(|v| *v != SortType::Manual)
                    {
                        report.sorted_fields.push((name.clone(), direction));
                    }
                }
            },
            Tag::Page => report.custom_items |= attr(b"item").is_some(),
            Tag::Location => report.custom_items |= attr(b"colPageCount").is_some_and(|v| v != "1"),
            Tag::SortScope if axis => by_value = true,
            Tag::Filter => {
                filters += 1;
                let fld = attr(b"fld").and_then(|v| v.parse::<u32>().ok());
                let kind = attr(b"type").unwrap_or_default();
                count =
                    kind == "count" && fld == row && attr(b"iMeasureFld").as_deref() == Some("0");
                if let Some(op) = LABELS.iter().position(|l| l.1 == kind)
                    && let Some(column) = fld.and_then(|i| report.table.field_names.get(i as usize))
                    && let Some(a) = text(b"stringValue1")
                {
                    let b = text(b"stringValue2").unwrap_or_default();
                    let name = LABELS[op].0;
                    if op < 10 {
                        report.selection.label_filter = Some(format!("{column}:{name}:{a}"));
                    } else if !a.contains([':', ',']) && !b.contains([':', ',']) && !b.is_empty() {
                        report.selection.label_filter = Some(format!("{column}:{name}:{a}:{b}"));
                    } else {
                        report.custom_items = true;
                    }
                    report.selection.saved = Some(Caption {
                        column: column.clone(),
                        op,
                        first: a,
                        second: b,
                    });
                }
            },
            Tag::Top if count && flag(b"top") != Some(false) && flag(b"percent") != Some(true) => {
                report.selection.top_n = attr(b"val").and_then(|v| v.parse().ok());
            },
            Tag::Item if axis && !collapsed && flag(b"sd") == Some(false) => {
                if let Some(name) = field_name {
                    report.collapsed_fields.push(name.clone());
                }
                collapsed = true;
            },
            Tag::Item
                if !report.custom_items
                    && (e.attributes_raw().contains(&b'h')
                        || e.attributes_raw().contains(&b's')) =>
            {
                report.custom_items = flag(b"h") == Some(true) || flag(b"s") == Some(true);
            },
            // [MS-XLSX] 2.6.31 places fillDownLabels on x14:pivotField.
            Tag::Labels if flag(b"fillDownLabels") == Some(true) => {
                repeated.push(field);
                report.repeat_labels |= axis;
            },
            Tag::DataField => {
                report
                    .number_formats
                    .push(attr(b"numFmtId").and_then(|s| s.parse().ok()));
                let mode = attr(b"showDataAs");
                let parsed = Display::parse(mode.as_deref().unwrap_or("normal"));
                report.displays_known &= parsed.is_some();
                report.displays.push(parsed.unwrap_or_default());
            },
            _ => {},
        }
        Ok(())
    })?;
    (s.repeat_labels, s.repeat_inner) = axes.repeated(&repeated);
    report.custom_items |= s.repeat_labels.is_none();
    report.custom_items |= filters
        != usize::from(report.selection.top_n.is_some())
            + usize::from(report.selection.label_filter.is_some());
    if let Some((_, direction)) = report.sorted_fields.first() {
        report.selection.order = Some(
            match (by_value, custom, *direction == SortType::Ascending) {
                (true, _, true) => Order::ValueAscending,
                (true, _, _) => Order::ValueDescending,
                (_, true, true) => Order::CustomAscending,
                (_, true, _) => Order::CustomDescending,
                (_, _, true) => Order::Ascending,
                _ => Order::Descending,
            },
        );
    }
    Ok(())
}
