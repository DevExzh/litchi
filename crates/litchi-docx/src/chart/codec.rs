#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
#![expect(
    clippy::shadow_unrelated,
    reason = "local parser names mirror the OOXML role currently being decoded"
)]
//! XML discovery, validation, and shared `DrawingML` schema delegation.

use super::model::{
    COLOR_STYLE_CT, Conformance, Graph, MAX_CHART_XML, MAX_CHARTS, MAX_COMPANION_XML,
    MAX_TOTAL_BYTES, MAX_WORKBOOK_BYTES, R, RS, STYLE_CT,
};
use crate::error::{Error, Result};
use litchi_ooxml_common::mce::{Capabilities, Limits as MceLimits, process_markup_compatibility};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_ooxml_common::xml::attributes::SeenNames;
use litchi_opc::PackURI;
use litchi_opc::constants::relationship_type as rt;
use litchi_opc::part::Part;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::collections::{BTreeSet, HashSet};
use std::io::Cursor;

/// Fully resolved attribute triple: `(namespace, local name, unescaped value)`.
type ResolvedAttribute = (String, String, String);
/// Fully resolved element triple: `(namespace, local name, attributes)`.
type ResolvedElement = (String, String, Vec<ResolvedAttribute>);

#[derive(Default)]
pub(crate) struct ChartScan {
    pub(crate) workbook_id: Option<String>,
    external_depth: Option<usize>,
    external_count: usize,
}

#[derive(Default)]
struct ScanState {
    nodes: usize,
    attributes: usize,
    attribute_bytes: usize,
}

pub(crate) fn validate_graph_value(graph: &Graph) -> Result<()> {
    validate_graph_value_with_limits(graph, &super::Limits::DEFAULT)
}

pub(crate) fn validate_graph_value_with_limits(
    graph: &Graph,
    policy: &super::Limits,
) -> Result<()> {
    if graph.charts.len() > MAX_CHARTS {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::Count,
            actual: graph.charts.len(),
            maximum: MAX_CHARTS,
        });
    }
    let mut total = 0usize;
    let mut document_ids = HashSet::new();
    let mut parts = HashSet::new();
    for chart in &graph.charts {
        validate_id(&chart.document_relationship_id)?;
        if !document_ids.insert(chart.document_relationship_id.as_str()) {
            return Err(invalid("document chart relationship IDs collide"));
        }
        if chart.content_type != super::model::CHART_CT {
            return Err(invalid("chart has invalid content type"));
        }
        let uri = PackURI::new(&chart.part_name).map_err(Error::InvalidUri)?;
        validate_leaf_path(&uri, "/word/charts/", "chart")?;
        if !parts.insert(chart.part_name.as_str()) {
            return Err(invalid("chart resource part names collide"));
        }
        let scan = scan_chart_xml_with_limits(&chart.data, graph.conformance, policy)?;
        add_total(
            &mut total,
            chart.data.len(),
            MAX_CHART_XML,
            crate::chart::LimitKind::Bytes,
        )?;
        if chart.styles.len() > super::model::MAX_COMPANIONS
            || chart.color_styles.len() > super::model::MAX_COMPANIONS
        {
            return Err(if chart.styles.len() > super::model::MAX_COMPANIONS {
                Error::ChartLimit {
                    kind: crate::chart::LimitKind::CompanionCount,
                    actual: chart.styles.len(),
                    maximum: super::model::MAX_COMPANIONS,
                }
            } else {
                Error::ChartLimit {
                    kind: crate::chart::LimitKind::CompanionCount,
                    actual: chart.color_styles.len(),
                    maximum: super::model::MAX_COMPANIONS,
                }
            });
        }
        let mut ids = HashSet::new();
        for (resources, content_type, root, label) in [
            (&chart.styles, STYLE_CT, "chartStyle", "chart style"),
            (
                &chart.color_styles,
                COLOR_STYLE_CT,
                "colorStyle",
                "chart color style",
            ),
        ] {
            for resource in resources {
                validate_id(&resource.relationship_id)?;
                if !ids.insert(resource.relationship_id.as_str()) {
                    return Err(invalid("chart relationship IDs collide"));
                }
                if resource.content_type != content_type {
                    return Err(invalid(format!("{label} has invalid content type")));
                }
                let uri = PackURI::new(&resource.part_name).map_err(Error::InvalidUri)?;
                validate_leaf_path(&uri, "/word/charts/", label)?;
                if !parts.insert(resource.part_name.as_str()) {
                    return Err(invalid("chart resource part names collide"));
                }
                validate_companion_xml_with_limits(
                    &resource.data,
                    policy.companion_xml_bytes(),
                    root,
                    label,
                    policy,
                )?;
                add_total(
                    &mut total,
                    resource.data.len(),
                    MAX_COMPANION_XML,
                    crate::chart::LimitKind::CompanionBytes,
                )?;
            }
        }
        let workbook_id = if let Some(workbook) = &chart.workbook {
            validate_id(&workbook.relationship_id)?;
            if !ids.insert(workbook.relationship_id.as_str()) {
                return Err(invalid("chart relationship IDs collide"));
            }
            let uri = PackURI::new(&workbook.part_name).map_err(Error::InvalidUri)?;
            validate_leaf_path(&uri, "/word/embeddings/", "embedded workbook")?;
            if !workbook.content_type.validates_path(uri.as_str())
                || !parts.insert(workbook.part_name.as_str())
            {
                return Err(invalid(
                    "embedded workbook path, suffix, or ownership is invalid",
                ));
            }
            add_total(
                &mut total,
                workbook.data.len(),
                MAX_WORKBOOK_BYTES,
                crate::chart::LimitKind::EmbeddedWorkbookBytes,
            )?;
            Some(workbook.relationship_id.as_str())
        } else {
            None
        };
        if scan.workbook_id.as_deref() != workbook_id {
            return Err(invalid(
                "chart externalData and embedded workbook metadata differ",
            ));
        }
    }
    Ok(())
}

pub(crate) fn document_references_with_limits(
    xml: &[u8],
    policy: &super::Limits,
) -> Result<(Conformance, Vec<String>)> {
    for conformance in [Conformance::Transitional, Conformance::Strict] {
        if let Ok(value) = scan_document_xml(xml, conformance, policy) {
            return Ok((conformance, value));
        }
    }
    Err(invalid("invalid DOCX document root or chart anchors"))
}

fn scan_document_xml(
    xml: &[u8],
    conformance: Conformance,
    policy: &super::Limits,
) -> Result<Vec<String>> {
    if xml.len() > policy.document_xml_bytes() {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::DocumentXmlBytes,
            actual: xml.len(),
            maximum: policy.document_xml_bytes(),
        });
    }
    let processed = process_markup(xml, policy, policy.document_xml_bytes())?;
    if processed.len() > policy.document_xml_bytes() {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::ProcessedDocumentXmlBytes,
            actual: processed.len(),
            maximum: policy.document_xml_bytes(),
        });
    }
    let mut reader = NsReader::from_reader(processed.as_ref());
    reader.config_mut().trim_text(false);
    let mut depth = 0usize;
    let mut limits = ScanState::default();
    let mut root = false;
    let mut frames: Vec<(usize, usize)> = Vec::new();
    let mut references = Vec::new();
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(element) => {
                depth += 1;
                structure(&mut limits, depth, policy)?;
                let (ns, local, attrs) = element_info(&reader, &element, &mut limits, policy)?;
                if !root {
                    if ns != conformance.w() || local != "document" {
                        return Err(invalid("invalid document root or namespace"));
                    }
                    root = true;
                }
                if ns == conformance.a() && local == "graphicData" {
                    if attr(&attrs, "", "uri") == Some(conformance.c()) {
                        frames.push((depth, 0));
                    }
                } else if ns == conformance.c() && local == "chart" {
                    let Some(frame) = frames.last_mut() else {
                        return Err(invalid("chart element is outside chart graphicData"));
                    };
                    frame.1 += 1;
                    let id = required_rel_id(&attrs, conformance)?;
                    references.push(id.to_owned());
                }
            },
            Event::Empty(element) => {
                structure(&mut limits, depth + 1, policy)?;
                let (ns, local, attrs) = element_info(&reader, &element, &mut limits, policy)?;
                if !root {
                    if ns != conformance.w() || local != "document" {
                        return Err(invalid("invalid document root or namespace"));
                    }
                    root = true;
                }
                if ns == conformance.a()
                    && local == "graphicData"
                    && attr(&attrs, "", "uri") == Some(conformance.c())
                {
                    return Err(invalid("chart graphicData lacks chart child"));
                }
                if ns == conformance.c() && local == "chart" {
                    let Some(frame) = frames.last_mut() else {
                        return Err(invalid("chart element is outside chart graphicData"));
                    };
                    frame.1 += 1;
                    references.push(required_rel_id(&attrs, conformance)?.to_owned());
                }
            },
            Event::End(_) => {
                if let Some((_, count)) = frames.pop_if(|frame| frame.0 == depth)
                    && count != 1
                {
                    return Err(invalid(
                        "chart graphicData must contain exactly one chart reference",
                    ));
                }
                if depth == 0 {
                    return Err(invalid("unexpected document XML closing element"));
                }
                depth -= 1;
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::CData(_) => return Err(invalid("CDATA is rejected")),
            Event::Eof => break,
            Event::Text(_) | Event::Comment(_) | Event::Decl(_) | Event::GeneralRef(_) => {},
        }
    }
    if !root || depth != 0 || !frames.is_empty() {
        return Err(invalid("missing or unterminated document root"));
    }
    Ok(references)
}

pub(crate) fn scan_chart_xml_with_limits(
    xml: &[u8],
    conformance: Conformance,
    policy: &super::Limits,
) -> Result<ChartScan> {
    if xml.len() > policy.chart_xml_bytes() {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::XmlBytes,
            actual: xml.len(),
            maximum: policy.chart_xml_bytes(),
        });
    }
    let mut drawing_limits = litchi_drawingml::chart::Limits::DEFAULT;
    drawing_limits.max_input_bytes = policy.chart_xml_bytes().min(drawing_limits.max_input_bytes);
    drawing_limits.max_output_bytes = policy
        .chart_xml_bytes()
        .min(drawing_limits.max_output_bytes);
    drawing_limits.max_xml_depth = policy.depth().min(drawing_limits.max_xml_depth);
    drawing_limits.max_xml_nodes = policy.nodes().min(drawing_limits.max_xml_nodes);
    drawing_limits.max_xml_attributes = policy.attributes().min(drawing_limits.max_xml_attributes);
    drawing_limits.max_attribute_value_bytes = policy
        .attribute_bytes()
        .min(drawing_limits.max_attribute_value_bytes);
    litchi_drawingml::chart::reader::read(Cursor::new(xml), &drawing_limits)
        .map_err(|error| drawing_error(error, "DrawingML chart schema"))?;
    let processed = process_markup(xml, policy, policy.chart_xml_bytes())?;
    if processed.len() > policy.chart_xml_bytes() {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::ProcessedChartXmlBytes,
            actual: processed.len(),
            maximum: policy.chart_xml_bytes(),
        });
    }
    let mut reader = NsReader::from_reader(processed.as_ref());
    reader.config_mut().trim_text(false);
    let mut depth = 0usize;
    let mut limits = ScanState::default();
    let mut root = false;
    let mut scan = ChartScan::default();
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(element) => {
                depth += 1;
                structure(&mut limits, depth, policy)?;
                let (ns, local, attrs) = element_info(&reader, &element, &mut limits, policy)?;
                if !root {
                    if ns != conformance.c() || local != "chartSpace" {
                        return Err(invalid("invalid chartSpace root or namespace"));
                    }
                    if attr(&attrs, "", "fallbackImg").is_some() {
                        return Err(invalid("chart fallback image relationship is unsupported"));
                    }
                    root = true;
                }
                inspect_chart_element(&ns, &local, &attrs, conformance, depth, &mut scan)?;
            },
            Event::Empty(element) => {
                structure(&mut limits, depth + 1, policy)?;
                let (ns, local, attrs) = element_info(&reader, &element, &mut limits, policy)?;
                if !root {
                    if ns != conformance.c() || local != "chartSpace" {
                        return Err(invalid("invalid chartSpace root or namespace"));
                    }
                    if attr(&attrs, "", "fallbackImg").is_some() {
                        return Err(invalid("chart fallback image relationship is unsupported"));
                    }
                    root = true;
                }
                inspect_chart_element(&ns, &local, &attrs, conformance, depth + 1, &mut scan)?;
                if ns == conformance.c() && local == "externalData" {
                    scan.external_depth = None;
                }
            },
            Event::End(_) => {
                if scan.external_depth == Some(depth) {
                    scan.external_depth = None;
                }
                if depth == 0 {
                    return Err(invalid("unexpected chart XML closing element"));
                }
                depth -= 1;
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::CData(_) => return Err(invalid("CDATA is rejected")),
            Event::Eof => break,
            Event::Text(_) | Event::Comment(_) | Event::Decl(_) | Event::GeneralRef(_) => {},
        }
    }
    if !root || depth != 0 {
        return Err(invalid("missing or unterminated chartSpace root"));
    }
    Ok(scan)
}

fn inspect_chart_element(
    ns: &str,
    local: &str,
    attrs: &[ResolvedAttribute],
    conformance: Conformance,
    depth: usize,
    scan: &mut ChartScan,
) -> Result<()> {
    if ns == conformance.c() && local == "externalData" {
        scan.external_count += 1;
        if scan.external_count > 1 {
            return Err(invalid("chart has multiple externalData elements"));
        }
        scan.external_depth = Some(depth);
        scan.workbook_id = Some(required_rel_id(attrs, conformance)?.to_owned());
    } else if ns == conformance.c() && local == "autoUpdate" {
        if scan.external_depth.is_none() {
            return Err(invalid("autoUpdate is outside externalData"));
        }
        match attr(attrs, "", "val") {
            Some("0" | "false") => {},
            _ => return Err(invalid("automatic chart data updates are rejected")),
        }
    }
    for (namespace, name, _) in attrs {
        if matches!(namespace.as_str(), R | RS)
            && !(ns == conformance.c()
                && local == "externalData"
                && namespace == conformance.r()
                && name == "id")
        {
            return Err(invalid(
                "chart XML contains an unsupported relationship reference",
            ));
        }
    }
    Ok(())
}

pub(crate) fn validate_companion_xml_with_limits(
    xml: &[u8],
    max: usize,
    root_name: &str,
    label: &str,
    policy: &super::Limits,
) -> Result<()> {
    if xml.len() > max {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::CompanionXmlBytes,
            actual: xml.len(),
            maximum: max,
        });
    }
    let processed = process_markup(xml, policy, max)?;
    if processed.len() > max {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::ProcessedCompanionXmlBytes,
            actual: processed.len(),
            maximum: max,
        });
    }
    let result = match root_name {
        "chartStyle" => {
            let mut drawing_limits = litchi_drawingml::chart::Limits::DEFAULT;
            drawing_limits.max_input_bytes = max.min(drawing_limits.max_input_bytes);
            drawing_limits.max_output_bytes = max.min(drawing_limits.max_output_bytes);
            drawing_limits.max_style_bytes = max.min(drawing_limits.max_style_bytes);
            drawing_limits.max_style_depth = policy.depth().min(drawing_limits.max_style_depth);
            drawing_limits.max_style_nodes = policy.nodes().min(drawing_limits.max_style_nodes);
            drawing_limits.max_style_attributes =
                policy.attributes().min(drawing_limits.max_style_attributes);
            drawing_limits.max_style_string_bytes = policy
                .attribute_bytes()
                .min(drawing_limits.max_style_string_bytes);
            litchi_drawingml::chart::style::parse(processed.as_ref(), &drawing_limits).map(|_| ())
        },
        "colorStyle" => {
            let mut drawing_limits = litchi_drawingml::chart::Limits::DEFAULT;
            drawing_limits.max_input_bytes = max.min(drawing_limits.max_input_bytes);
            drawing_limits.max_output_bytes = max.min(drawing_limits.max_output_bytes);
            drawing_limits.max_style_bytes = max.min(drawing_limits.max_style_bytes);
            drawing_limits.max_style_depth = policy.depth().min(drawing_limits.max_style_depth);
            drawing_limits.max_style_nodes = policy.nodes().min(drawing_limits.max_style_nodes);
            drawing_limits.max_style_attributes =
                policy.attributes().min(drawing_limits.max_style_attributes);
            drawing_limits.max_style_string_bytes = policy
                .attribute_bytes()
                .min(drawing_limits.max_style_string_bytes);
            litchi_drawingml::chart::style::parse_color(processed.as_ref(), &drawing_limits)
                .map(|_| ())
        },
        _ => return Err(invalid(format!("unsupported {label} root"))),
    };
    result.map_err(|error| drawing_error(error, label))
}

fn drawing_error(error: litchi_drawingml::Error, context: &str) -> Error {
    match error {
        litchi_drawingml::Error::Invalid(_)
        | litchi_drawingml::Error::Geometry(_)
        | litchi_drawingml::Error::Xml(_) => invalid(format!("{context} is invalid")),
        error => Error::Drawing(error),
    }
}

fn element_info(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    limits: &mut ScanState,
    policy: &super::Limits,
) -> Result<ResolvedElement> {
    let namespace = resolved(reader.resolver().resolve_element(element.name()).0)?;
    let local = std::str::from_utf8(element.local_name().as_ref())
        .map_err(xml_error)?
        .to_owned();
    let mut values = Vec::new();
    // The expanded names in `values`, as `(namespace, local name)` bytes, so
    // that each duplicate check costs `O(log n)` rather than a scan of `values`.
    let mut expanded_names = SeenNames::new();
    for item in element.checked_attributes() {
        let item = item.map_err(xml_error)?;
        let raw = item.key.as_ref();
        if raw == b"xmlns" || raw.starts_with(b"xmlns:") {
            continue;
        }
        limits.attributes += 1;
        if limits.attributes > policy.attributes() {
            return Err(Error::ChartLimit {
                kind: crate::chart::LimitKind::XmlAttributeCount,
                actual: limits.attributes,
                maximum: policy.attributes(),
            });
        }
        let (namespace, name) = reader.resolver().resolve_attribute(item.key);
        // `resolved` maps an unbound name to the empty namespace, and a bound
        // namespace is never empty, so equal keys mean equal resolved names.
        let expanded_name: (&[u8], &[u8]) = match &namespace {
            ResolveResult::Bound(Namespace(value)) => (*value, name.into_inner()),
            ResolveResult::Unbound | ResolveResult::Unknown(_) => (&[], name.into_inner()),
        };
        let namespace = resolved(namespace)?;
        let name = std::str::from_utf8(name.as_ref())
            .map_err(xml_error)?
            .to_owned();
        let raw_value = std::str::from_utf8(item.value.as_ref()).map_err(xml_error)?;
        let value = quick_xml::escape::unescape(raw_value)
            .map_err(xml_error)?
            .into_owned();
        limits.attribute_bytes = limits
            .attribute_bytes
            .checked_add(namespace.len() + name.len() + value.len())
            .ok_or(Error::ChartLimit {
                kind: crate::chart::LimitKind::XmlAttributeBytes,
                actual: usize::MAX,
                maximum: policy.attribute_bytes(),
            })?;
        if limits.attribute_bytes > policy.attribute_bytes() {
            return Err(Error::ChartLimit {
                kind: crate::chart::LimitKind::XmlAttributeBytes,
                actual: limits.attribute_bytes,
                maximum: policy.attribute_bytes(),
            });
        }
        if !expanded_names.insert(expanded_name) {
            return Err(invalid("duplicate expanded XML attribute"));
        }
        values.push((namespace, name, value));
    }
    Ok((namespace, local, values))
}

fn required_rel_id(attrs: &[ResolvedAttribute], conformance: Conformance) -> Result<&str> {
    let value = attr(attrs, conformance.r(), "id")
        .ok_or_else(|| invalid("chart reference lacks relationship ID"))?;
    if attrs
        .iter()
        .any(|(namespace, name, _)| !(namespace == conformance.r() && name == "id"))
    {
        return Err(invalid("chart reference has unsupported attributes"));
    }
    validate_id(value)?;
    Ok(value)
}

fn attr<'a>(attrs: &'a [ResolvedAttribute], namespace: &str, name: &str) -> Option<&'a str> {
    attrs
        .iter()
        .find(|(ns, n, _)| ns == namespace && n == name)
        .map(|(_, _, value)| value.as_str())
}

fn structure(limits: &mut ScanState, depth: usize, policy: &super::Limits) -> Result<()> {
    limits.nodes += 1;
    if limits.nodes > policy.nodes() || depth > policy.depth() {
        return Err(if limits.nodes > policy.nodes() {
            Error::ChartLimit {
                kind: crate::chart::LimitKind::XmlStructure,
                actual: limits.nodes,
                maximum: policy.nodes(),
            }
        } else {
            Error::ChartLimit {
                kind: crate::chart::LimitKind::XmlStructure,
                actual: depth,
                maximum: policy.depth(),
            }
        });
    }
    Ok(())
}

fn process_markup(xml: &[u8], policy: &super::Limits, output_maximum: usize) -> Result<Vec<u8>> {
    let limits = MceLimits {
        max_input_bytes: policy.document_xml_bytes().max(policy.chart_xml_bytes()),
        max_output_bytes: output_maximum,
        max_depth: policy.depth(),
        max_namespace_bindings: policy.attributes(),
        max_directive_tokens: policy.nodes(),
        max_choices_per_alternate: policy.nodes(),
        max_attributes_per_element: policy
            .attributes()
            .min(litchi_ooxml_common::mce::ATTRIBUTES_PER_ELEMENT_CEILING),
    };
    process_markup_compatibility(xml, &Capabilities::default(), &limits)
        .map(|output| output.xml.into_owned())
        .map_err(Error::from)
}

pub(crate) fn ownership(graph: &Graph) -> BTreeSet<String> {
    graph
        .charts
        .iter()
        .flat_map(|chart| {
            std::iter::once(chart.part_name.clone())
                .chain(
                    chart
                        .styles
                        .iter()
                        .map(|resource| resource.part_name.clone()),
                )
                .chain(
                    chart
                        .color_styles
                        .iter()
                        .map(|resource| resource.part_name.clone()),
                )
                .chain(
                    chart
                        .workbook
                        .iter()
                        .map(|resource| resource.part_name.clone()),
                )
        })
        .collect()
}

pub(crate) fn relationship_target(
    part: &dyn Part,
    relationship: &litchi_opc::Relationship,
) -> Result<PackURI> {
    if relationship.is_external() {
        return Err(invalid("external relationship is rejected"));
    }
    PackURI::from_rel_ref(part.partname().base_uri(), relationship.target_ref()).map_err(Error::Uri)
}

pub(crate) fn validate_leaf_path(uri: &PackURI, prefix: &str, label: &str) -> Result<()> {
    let Some(rest) = uri.as_str().strip_prefix(prefix) else {
        return Err(invalid(format!("{label} is outside {prefix}")));
    };
    if rest.is_empty()
        || rest.contains('/')
        || !rest
            .to_ascii_lowercase()
            .ends_with(if label == "embedded workbook" {
                ".xlsx"
            } else {
                ".xml"
            })
    {
        return Err(invalid(format!("invalid {label} path or suffix")));
    }
    Ok(())
}

pub(crate) fn require_content_type(part: &dyn Part, expected: &str, label: &str) -> Result<()> {
    if part.content_type() == expected {
        Ok(())
    } else {
        Err(invalid(format!("{label} has invalid content type")))
    }
}

pub(crate) fn is_chart_rel(value: &str) -> bool {
    matches!(value, rt::CHART | rt::STRICT_CHART)
}

pub(crate) fn validate_id(value: &str) -> Result<()> {
    let mut bytes = value.bytes();
    let Some(first) = bytes.next() else {
        return Err(invalid("relationship ID is empty"));
    };
    if !(first.is_ascii_alphabetic() || first == b'_')
        || !bytes.all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.'))
    {
        Err(invalid("invalid relationship ID"))
    } else {
        Ok(())
    }
}

pub(crate) fn add_total(
    total: &mut usize,
    size: usize,
    individual: usize,
    kind: crate::chart::LimitKind,
) -> Result<()> {
    if size > individual {
        return Err(Error::ChartLimit {
            kind,
            actual: size,
            maximum: individual,
        });
    }
    *total = total.checked_add(size).ok_or(Error::ChartLimit {
        kind: crate::chart::LimitKind::AggregateBytes,
        actual: usize::MAX,
        maximum: MAX_TOTAL_BYTES,
    })?;
    if *total > MAX_TOTAL_BYTES {
        return Err(Error::ChartLimit {
            kind: crate::chart::LimitKind::AggregateBytes,
            actual: *total,
            maximum: MAX_TOTAL_BYTES,
        });
    }
    Ok(())
}

fn resolved(value: ResolveResult<'_>) -> Result<String> {
    match value {
        ResolveResult::Bound(Namespace(value)) => {
            Ok(std::str::from_utf8(value).map_err(xml_error)?.to_owned())
        },
        ResolveResult::Unbound => Ok(String::new()),
        ResolveResult::Unknown(prefix) => Err(invalid(format!(
            "unbound XML prefix '{}'",
            String::from_utf8_lossy(prefix.as_ref())
        ))),
    }
}

fn xml_error(error: impl std::fmt::Display) -> Error {
    Error::Xml(error.to_string())
}

pub(crate) fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

#[cfg(test)]
mod attribute_tests {
    use super::{ResolvedAttribute, ScanState, element_info};
    use crate::error::{Error, Result};
    use quick_xml::events::Event;
    use quick_xml::reader::NsReader;

    /// The attributes `element_info` resolves on the first start tag of `xml`.
    fn attributes(xml: &str) -> Result<Vec<ResolvedAttribute>> {
        let mut reader = NsReader::from_reader(xml.as_bytes());
        let mut limits = ScanState::default();
        loop {
            match reader
                .read_event()
                .map_err(|error| Error::Xml(error.to_string()))?
            {
                Event::Start(element) | Event::Empty(element) => {
                    return element_info(
                        &reader,
                        &element,
                        &mut limits,
                        &super::super::Limits::DEFAULT,
                    )
                    .map(|(_, _, attributes)| attributes);
                },
                Event::Eof => panic!("the fixture has a start tag"),
                _ => {},
            }
        }
    }

    /// ` a00000=""` onwards: `count` distinct unprefixed names.
    fn distinct_attributes(count: usize) -> String {
        (0..count)
            .map(|index| format!(" a{index:05}=\"\""))
            .collect()
    }

    fn is_duplicate_refusal(result: &Result<Vec<ResolvedAttribute>>) -> bool {
        matches!(result, Err(Error::InvalidFormat(message)) if message == "duplicate expanded XML attribute")
    }

    #[test]
    fn expanded_attribute_names_are_refused_once_repeated() {
        assert_eq!(
            attributes(r#"<e xmlns:c="urn:c" c:a="1" a="2"/>"#).unwrap(),
            [
                ("urn:c".to_owned(), "a".to_owned(), "1".to_owned()),
                (String::new(), "a".to_owned(), "2".to_owned()),
            ]
        );
        assert!(is_duplicate_refusal(&attributes(
            r#"<e xmlns:c="urn:c" xmlns:d="urn:c" c:a="1" d:a="2"/>"#
        )));
        assert!(matches!(
            attributes(r#"<e a="1" a="2"/>"#),
            Err(Error::Xml(message)) if message.contains("duplicated attribute")
        ));

        let names = distinct_attributes(50_000);
        let read = attributes(&format!(r#"<e xmlns:c="urn:c"{names} c:a00000="1"/>"#)).unwrap();
        assert_eq!(read.len(), 50_001);
        assert_eq!(
            read.last().unwrap(),
            &("urn:c".to_owned(), "a00000".to_owned(), "1".to_owned())
        );
        assert!(is_duplicate_refusal(&attributes(&format!(
            r#"<e xmlns:c="urn:c" xmlns:d="urn:c"{names} c:a="1" d:a="2"/>"#
        ))));
    }
}
