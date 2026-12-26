//! Worksheet PivotTable reports. Resolve the view and cache definition only
//! when enumerating pivots. Saved cache records and worksheet cells stay lazy.

use super::super::{
    Display, Order, PivotTable, Selection,
    create::selection::{Caption, LABELS},
    styles::Style,
};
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
use quick_xml::{NsReader, events::Event, name::ResolveResult};

mod edit;
pub(crate) use edit::{apply, rewrite};

/// Report form shared by the view and its axis fields.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Layout {
    Compact,
    Outline,
    Tabular,
    /// Tabular layout with in-grid field drop zones.
    Classic,
}

/// Presentation settings. Unspecified settings are preserved on edit.
#[derive(Debug, Clone, Default)]
pub struct Settings {
    pub name: Option<String>,
    pub style: Style,
    pub row_grand_totals: Option<bool>,
    pub col_grand_totals: Option<bool>,
    pub grand_total_caption: Option<String>,
    pub layout: Option<Layout>,
    /// Merge and center outer item labels.
    pub merge_labels: Option<bool>,
    /// Insert a blank row after each group of the outermost row field.
    pub blank_rows: Option<bool>,
    /// Default subtotal for the outer row field, or the outer column field
    /// when there are no row fields. Edits target the outer field of each axis.
    pub subtotals: Option<bool>,
    /// Apply a default subtotal to every row and column field on edit.
    pub default_subtotal: Option<bool>,
    /// Repeat outer item labels, or turn off repetition on both axes.
    /// When reading, absent for field-specific repeat settings.
    pub repeat_labels: Option<bool>,
}

/// A pivot view with display settings and cache-backed field names.
#[derive(Debug, Clone)]
pub struct Report {
    pub table: PivotTable,
    /// How each measure is displayed.
    pub displays: Vec<Display>,
    /// Whether all data-field calculations are recognized.
    pub displays_known: bool,
    /// Whether the report has item selections, groups or a page layout
    /// that cannot be expressed by a new worksheet report.
    pub custom_items: bool,
    pub selection: Selection,
    pub settings: Settings,
    /// Refresh policy if the table has a readable cache.
    pub refresh_on_load: Option<bool>,
    /// Whether the values field is placed on rows.
    pub data_on_rows: bool,
    /// Caption used for the values field.
    pub data_caption: String,
    /// Whether any axis field requests repeated labels.
    pub repeat_labels: bool,
    /// Whether an axis field is also a data field.
    pub axis_as_data_field: bool,
    /// Axis fields with at least one collapsed item.
    pub collapsed_fields: Vec<String>,
    /// Axis fields with explicit ascending or descending sort order.
    pub sorted_fields: Vec<(String, super::super::SortType)>,
    /// Number format IDs in data field order. An absent ID inherits formatting.
    pub number_formats: Vec<Option<u32>>,
}

fn table_names(rels: &Relationships) -> Result<Vec<PackURI>> {
    related_names(rels, &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE])
}

fn cache_name(rels: &Relationships) -> Option<PackURI> {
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
fn candidate(xml: &[u8]) -> bool {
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
        && MARKERS
            .iter()
            .any(|needle| memchr::memmem::find(xml, needle).is_some())
        && crate::pivot::edit::replayable(xml)
}

pub(crate) fn eager(package: &OpcPackage, sheet: &PackURI, name: &str) -> Result<Vec<Report>> {
    eager_reports(package, sheet, name, false)
}

pub(crate) fn eager_reports(
    package: &OpcPackage,
    sheet: &PackURI,
    name: &str,
    replay: bool,
) -> Result<Vec<Report>> {
    let limits = package.read_limits();
    let names = table_names(package.get_part(sheet)?.rels())?;
    if replay && names.len() != 1 {
        return Ok(Vec::new());
    }
    let mut reports = Vec::with_capacity(names.len());
    for uri in &names {
        let part = package.get_part(uri)?;
        if replay && !candidate(part.blob()) {
            continue;
        }
        let cache = cache_name(part.rels())
            .and_then(|uri| package.get_part(&uri).ok())
            .filter(|p| p.content_type() == ct::SML_PIVOT_CACHE_DEFINITION);
        reports.push(read(
            name,
            part.content_type(),
            part.blob(),
            cache.map(|c| c.blob()),
            limits,
        )?);
    }
    Ok(reports)
}

pub(crate) fn source(
    package: &SourceBackedPackage,
    sheet: &PackURI,
    name: &str,
    replay: bool,
) -> Result<Vec<Report>> {
    let limits = package.read_limits();
    let names = table_names(package.part(sheet)?.rels())?;
    if replay && names.len() != 1 {
        return Ok(Vec::new());
    }
    let mut reports = Vec::with_capacity(names.len());
    for uri in &names {
        let part = package.part(uri)?;
        let xml = part.data()?;
        if replay && !candidate(xml.as_bytes()) {
            continue;
        }
        let cache = cache_name(part.rels())
            .and_then(|uri| package.part(&uri).ok())
            .filter(|p| p.content_type() == ct::SML_PIVOT_CACHE_DEFINITION)
            .map(|c| c.data())
            .transpose()?;
        reports.push(read(
            name,
            part.content_type(),
            xml.as_bytes(),
            cache.as_ref().map(|c| c.as_bytes()),
            limits,
        )?);
    }
    Ok(reports)
}

fn read(
    sheet: &str,
    content_type: &str,
    xml: &[u8],
    cache: Option<&[u8]>,
    limits: SourceLimits,
) -> Result<Report> {
    if content_type != ct::SML_PIVOT_TABLE {
        return Err(invalid("unexpected pivot table content type"));
    }
    validate_xml_limits(xml, limits)?;
    // Some producers omit the definition or use an unsupported cache type.
    // Keep the independently readable table in those cases.
    let mut parser = parse(xml, sheet)?;
    let row = parser.row_indexes.first().copied();
    let col = parser.column_indexes.first().copied();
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
        settings: Settings::default(),
        selection: Selection::default(),
        displays: Vec::new(),
        displays_known: true,
        custom_items,
        refresh_on_load,
        data_on_rows: false,
        data_caption: String::new(),
        repeat_labels: false,
        axis_as_data_field: false,
        collapsed_fields: Vec::new(),
        sorted_fields: Vec::new(),
        number_formats: Vec::new(),
    };
    report.inspect(xml, row, col)?;
    Ok(report)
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
                        Some(Root | Fields | Field | Items | Cache | CacheSource)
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
struct Cache {
    groups: bool,
    root: usize,
    fields: Vec<String>,
    refresh_on_load: bool,
    enable_refresh: bool,
    worksheet: bool,
    linked: bool,
    source_ref: Option<String>,
    source_worksheet: Option<String>,
    source_name: Option<String>,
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
                // Preserve field names even when the source points outside the workbook.
                for attr in e.checked_attributes() {
                    let attr = attr.map_err(malformed)?;
                    if attr.key.local_name().as_ref() == b"id" {
                        cache.linked = true;
                    }
                }
                cache.source_ref = unqualified_attribute_value(e, b"ref", decoder)?;
                cache.source_name = optional_xstring(e, b"name", decoder)?;
                cache.source_worksheet = optional_xstring(e, b"sheet", decoder)?;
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
fn attribute(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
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

// One report setting can describe no repetition or exactly the first
// field of each axis. Field order in pivotFields need not match axis order.
struct Repeated {
    pending: [Option<u32>; 2],
    any: bool,
    extra: bool,
}

impl Repeated {
    fn new(pending: [Option<u32>; 2]) -> Self {
        Self {
            pending,
            any: false,
            extra: false,
        }
    }

    fn mark(&mut self, index: u32) {
        self.any = true;
        if let Some(field) = self.pending.iter_mut().find(|field| **field == Some(index)) {
            *field = None;
        } else {
            self.extra = true;
        }
    }

    fn setting(&self) -> Option<bool> {
        (!self.any || (!self.extra && self.pending == [None, None])).then_some(self.any)
    }
}

impl Report {
    /// Whether one sort direction and scope describe the entire report.
    pub fn uniform_sort(&self) -> bool {
        let Some((name, direction)) = self.sorted_fields.first() else {
            return true;
        };
        if self.selection.order.is_some_and(Order::by_value) {
            self.sorted_fields.len() == 1
                && self
                    .table
                    .row_fields
                    .first()
                    .is_some_and(|row| row.field_name == *name)
        } else {
            self.sorted_fields.len() == self.table.row_fields.len() + self.table.column_fields.len()
                && self.sorted_fields.iter().all(|(_, sort)| sort == direction)
        }
    }

    fn inspect(&mut self, xml: &[u8], row: Option<u32>, col: Option<u32>) -> Result<()> {
        use super::super::SortType;
        let s = &mut self.settings;
        s.name = Some(self.table.name.clone());
        let mut repeated = Repeated::new([row, col]);
        let mut field = 0;
        let mut names = self.table.field_names.iter().enumerate();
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
                    self.custom_items |= flag(b"pageOverThenDown") == Some(true)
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
                    self.data_on_rows = flag(b"dataOnRows").unwrap_or(matches!(
                        self.table.data_layout,
                        Some((super::super::PivotAxis::Row, _))
                    ));
                    self.data_caption = text(b"dataCaption").unwrap_or_default();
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
                    let (index, name) =
                        names.next().ok_or_else(|| invalid("missing pivot field"))?;
                    field = index as u32;
                    field_name = Some(name);
                    collapsed = false;
                    axis = matches!(attr(b"axis").as_deref(), Some("axisRow" | "axisCol"));
                    if axis {
                        let current = flag(b"defaultSubtotal").unwrap_or(true);
                        self.custom_items |=
                            subtotal.replace(current).is_some_and(|old| old != current);
                        self.axis_as_data_field |= flag(b"dataField") == Some(true);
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
                            self.sorted_fields.push((name.clone(), direction));
                        }
                    }
                },
                Tag::Page => self.custom_items |= attr(b"item").is_some(),
                Tag::Location => {
                    self.custom_items |= attr(b"colPageCount").is_some_and(|v| v != "1")
                },
                Tag::SortScope if axis => by_value = true,
                Tag::Filter => {
                    filters += 1;
                    let fld = attr(b"fld").and_then(|v| v.parse::<u32>().ok());
                    let kind = attr(b"type").unwrap_or_default();
                    count = kind == "count"
                        && fld == row
                        && attr(b"iMeasureFld").as_deref() == Some("0");
                    if let Some(op) = LABELS.iter().position(|l| l.1 == kind)
                        && let Some(column) =
                            fld.and_then(|i| self.table.field_names.get(i as usize))
                        && let Some(a) = text(b"stringValue1")
                    {
                        let b = text(b"stringValue2").unwrap_or_default();
                        let name = LABELS[op].0;
                        if op < 10 {
                            self.selection.label_filter = Some(format!("{column}:{name}:{a}"));
                        } else if !a.contains([':', ','])
                            && !b.contains([':', ','])
                            && !b.is_empty()
                        {
                            self.selection.label_filter = Some(format!("{column}:{name}:{a}:{b}"));
                        } else {
                            self.custom_items = true;
                        }
                        self.selection.saved = Some(Caption {
                            column: column.clone(),
                            op,
                            first: a,
                            second: b,
                        });
                    }
                },
                Tag::Top
                    if count && flag(b"top") != Some(false) && flag(b"percent") != Some(true) =>
                {
                    self.selection.top_n = attr(b"val").and_then(|v| v.parse().ok());
                },
                Tag::Item if axis && !collapsed && flag(b"sd") == Some(false) => {
                    if let Some(name) = field_name {
                        self.collapsed_fields.push(name.clone());
                    }
                    collapsed = true;
                },
                Tag::Item
                    if !self.custom_items
                        && (e.attributes_raw().contains(&b'h')
                            || e.attributes_raw().contains(&b's')) =>
                {
                    self.custom_items = flag(b"h") == Some(true) || flag(b"s") == Some(true);
                },
                // [MS-XLSX] 2.6.31 places fillDownLabels on x14:pivotField.
                Tag::Labels if flag(b"fillDownLabels") == Some(true) => {
                    repeated.mark(field);
                    self.repeat_labels |= axis;
                },
                Tag::DataField => {
                    self.number_formats
                        .push(attr(b"numFmtId").and_then(|s| s.parse().ok()));
                    let mode = attr(b"showDataAs");
                    let parsed = Display::parse(mode.as_deref().unwrap_or("normal"));
                    self.displays_known &= parsed.is_some();
                    self.displays.push(parsed.unwrap_or_default());
                },
                _ => {},
            }
            Ok(())
        })?;
        s.repeat_labels = repeated.setting();
        self.custom_items |= s.repeat_labels.is_none();
        self.custom_items |= filters
            != usize::from(self.selection.top_n.is_some())
                + usize::from(self.selection.label_filter.is_some());
        if let Some((_, direction)) = self.sorted_fields.first() {
            self.selection.order = Some(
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
}
