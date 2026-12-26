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
use quick_xml::{NsReader, events::Event, name::ResolveResult};

mod edit;
pub(crate) use edit::apply;

pub use litchi_sheet::pivot::{Layout, Report, Settings};

pub(crate) fn table_names(rels: &Relationships) -> Result<Vec<PackURI>> {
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
    let part = package.part(uri)?;
    let cache = cache_name(part.rels())
        .and_then(|uri| package.part(&uri).ok())
        .filter(|p| p.content_type() == ct::SML_PIVOT_CACHE_DEFINITION)
        .map(|c| c.data())
        .transpose();
    let cache = match cache {
        Ok(cache) => cache,
        Err(litchi_opc::OpcError::ZipError(_)) => {
            let data = part.data()?;
            let parser = checked_view(
                name,
                part.content_type(),
                data.as_bytes(),
                package.read_limits(),
            )?;
            return Ok(Report {
                table: parser.binding(),
                ..Report::default()
            });
        },
        Err(error) => return Err(error.into()),
    };
    read(
        name,
        part.content_type(),
        part.data()?.as_bytes(),
        cache.as_ref().map(|c| c.as_bytes()),
        package.read_limits(),
        labels,
    )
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
    let row = parser.row_indexes.first().copied();
    let outer = row.or_else(|| parser.column_indexes.first().copied());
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
        refresh_on_load,
        data_on_rows: false,
        data_caption: String::new(),
        repeat_labels: false,
        axis_as_data_field: false,
        collapsed_fields: Vec::new(),
        sorted_fields: Vec::new(),
        number_formats: Vec::new(),
    };
    inspect(&mut report, xml, row, outer)?;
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
    CacheFields,
    CacheField,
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
    let mut reader = NsReader::from_reader(xml);
    let mut stack = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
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
                        (None, b"pivotTableDefinition") => Root,
                        (Some(Root), b"pivotTableStyleInfo") => Style,
                        (Some(Root), b"pivotFields") => Fields,
                        (Some(Fields), b"pivotField") => Field,
                        (Some(Field), b"items") => Items,
                        (Some(Items), b"item") => Item,
                        (Some(Root), b"dataFields") => DataFields,
                        (Some(DataFields), b"dataField") => DataField,
                        (Some(Field), b"extLst") => Extensions,
                        (Some(Extensions), b"ext") => Extension,
                        (
                            Some(Root),
                            b"filters"
                            | b"rowHierarchiesUsage"
                            | b"colHierarchiesUsage"
                            | b"extLst",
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
                let end = reader.buffer_position() as usize;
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
                    visitor(tag, None, start..reader.buffer_position() as usize)?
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

fn inspect(report: &mut Report, xml: &[u8], row: Option<u32>, outer: Option<u32>) -> Result<()> {
    use super::super::SortType;
    let s = &mut report.settings;
    s.name = Some(report.table.name.clone());
    let mut names = report.table.field_names.iter().enumerate();
    let mut field_name = None;
    let mut collapsed = false;
    let mut axis = false;
    visit(xml, &mut |tag, e, _| {
        let Some(e) = e else { return Ok(()) };
        let decoder = e.decoder();
        let attr = |key: &[u8]| unqualified_attribute_value(e, key, decoder).ok().flatten();
        let flag = |key: &[u8]| match attr(key).as_deref() {
            Some("1" | "true") => Some(true),
            Some("0" | "false") => Some(false),
            _ => None,
        };
        let text = |key: &[u8]| optional_xstring(e, key, decoder).ok().flatten();
        match tag {
            Tag::Root => {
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
                field_name = Some(name);
                collapsed = false;
                axis = matches!(attr(b"axis").as_deref(), Some("axisRow" | "axisCol"));
                if axis {
                    report.axis_as_data_field |= flag(b"dataField") == Some(true);
                    if outer == Some(index as u32) {
                        s.subtotals = Some(flag(b"defaultSubtotal").unwrap_or(true));
                    }
                    if row == Some(index as u32) {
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
            Tag::Item if axis && !collapsed && flag(b"sd") == Some(false) => {
                if let Some(name) = field_name {
                    report.collapsed_fields.push(name.clone());
                }
                collapsed = true;
            },
            // [MS-XLSX] 2.6.31 places fillDownLabels on x14:pivotField.
            Tag::Labels if axis => report.repeat_labels |= flag(b"fillDownLabels") == Some(true),
            Tag::DataField => report
                .number_formats
                .push(attr(b"numFmtId").and_then(|s| s.parse().ok())),
            _ => {},
        }
        Ok(())
    })
    .map(drop)
}
