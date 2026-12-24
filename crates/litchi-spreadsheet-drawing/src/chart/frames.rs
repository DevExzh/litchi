//! Chart frames of a worksheet drawing part and the parts they refer to.
//!
//! Workbooks in XML and binary form keep charts in the same drawing and
//! chart parts. The functions here read the frames, place a new chart, move
//! a frame and take a chart out of a staged package; the workbook editors
//! own the transaction and the worksheet record that names the drawing.

use litchi_drawingml::chart::chartex;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part as _};
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;

use super::anchor::Anchor;
use crate::{Error, Result};

fn invalid(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}

const CHART_NS: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/chart";
const STRICT_CHART_NS: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/chart";
const RELATIONSHIP_NS: &[u8] =
    b"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_RELATIONSHIP_NS: &[u8] = b"http://purl.oclc.org/ooxml/officeDocument/relationships";

/// One ordinary chart frame of a worksheet drawing.
#[derive(Debug, Clone)]
pub struct Frame {
    /// The byte span of the frame's anchor element in the drawing XML.
    pub anchor: std::ops::Range<usize>,
    /// The chart relationship the frame names.
    pub relationship_id: String,
}

/// The ordinary chart frames of a drawing, and its largest `cNvPr` id.
#[derive(Debug, Clone)]
pub struct Inventory {
    /// The frames, in drawing order.
    pub frames: Vec<Frame>,
    max_id: u32,
    root_close: usize,
}

fn is_chart_namespace(namespace: &ResolveResult<'_>) -> bool {
    matches!(namespace, ResolveResult::Bound(ns) if ns.as_ref() == CHART_NS
        || ns.as_ref() == STRICT_CHART_NS
        || ns.as_ref() == chartex::NAMESPACE.as_bytes())
}

/// Whether a drawing relationship names a chart: an ordinary one, or an
/// extended (`cx:chartSpace`) one.
pub fn is_chart_relationship(reltype: &str) -> bool {
    matches!(reltype, rt::CHART | rt::STRICT_CHART) || reltype == chartex::RELATIONSHIP_TYPE
}

/// The content type a chart relationship's target must have.
pub fn chart_content_type(reltype: &str) -> &'static str {
    if reltype == chartex::RELATIONSHIP_TYPE {
        chartex::CONTENT_TYPE
    } else {
        ct::DML_CHART
    }
}

fn is_relationship_namespace(namespace: &ResolveResult<'_>) -> bool {
    matches!(namespace, ResolveResult::Bound(ns) if ns.as_ref() == RELATIONSHIP_NS || ns.as_ref() == STRICT_RELATIONSHIP_NS)
}

/// Read the chart frames of a drawing part.
///
/// # Errors
///
/// Returns [`Error::Invalid`] for malformed markup.
pub fn inventory(xml: &[u8]) -> Result<Inventory> {
    use litchi_core::xml::ReaderOrigin;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;
    let position = |reader: &NsReader<&[u8]>| {
        origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("worksheet drawing position overflow"))
    };
    let mut depth = 0_usize;
    let mut anchor_start = None;
    let mut anchor_chart: Option<String> = None;
    let mut frames = Vec::new();
    let mut max_id = 1_u32;
    let mut root_close = None;
    loop {
        let start = position(&reader)?;
        // The event borrows the input, not the reader: no copy is needed.
        let (in_chart_namespace, event) = {
            let (namespace, event) = reader
                .read_resolved_event()
                .map_err(|error| invalid(format!("worksheet drawing XML: {error}")))?;
            (is_chart_namespace(&namespace), event)
        };
        let end = position(&reader)?;
        let (element, empty) = match &event {
            Event::Start(element) => (Some(element), false),
            Event::Empty(element) => (Some(element), true),
            _ => (None, false),
        };
        if let Some(element) = element {
            if depth == 1 {
                anchor_start = Some(start);
                anchor_chart = None;
            }
            let local = element.local_name();
            if local.as_ref() == b"cNvPr" {
                for attribute in element.checked_attributes().flatten() {
                    if attribute.key.as_ref() == b"id"
                        && let Ok(value) = std::str::from_utf8(&attribute.value)
                        && let Ok(id) = value.trim().parse::<u32>()
                    {
                        max_id = max_id.max(id);
                    }
                }
            }
            if depth >= 2 && local.as_ref() == b"chart" && in_chart_namespace {
                for attribute in element.checked_attributes().flatten() {
                    let (attribute_ns, local_name) =
                        reader.resolver().resolve_attribute(attribute.key);
                    if local_name.as_ref() == b"id" && is_relationship_namespace(&attribute_ns) {
                        let value = attribute
                            .decoded_and_normalized_value(
                                quick_xml::XmlVersion::Implicit1_0,
                                reader.decoder(),
                            )
                            .map_err(|error| invalid(format!("chart relationship id: {error}")))?;
                        anchor_chart = Some(value.into_owned());
                    }
                }
            }
            if empty {
                if depth == 1 {
                    anchor_start = None;
                }
            } else {
                depth += 1;
            }
            continue;
        }
        match event {
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1
                    && let Some(anchor) = anchor_start.take()
                    && let Some(relationship_id) = anchor_chart.take()
                {
                    frames.push(Frame {
                        anchor: anchor..end,
                        relationship_id,
                    });
                }
                if depth == 0 {
                    root_close = Some(start);
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(Inventory {
        frames,
        max_id,
        root_close: root_close.ok_or_else(|| invalid("worksheet drawing has no root element"))?,
    })
}

/// The two-cell anchor of a frame: its value, and the byte spans and
/// qualified names of its `from` and `to` markers within the fragment.
struct Marker {
    anchor: Anchor,
    from: std::ops::Range<usize>,
    to: std::ops::Range<usize>,
    prefix: String,
}

/// Read the two-cell anchor of one anchor fragment; `None` for a one-cell
/// or absolute anchor.
fn marker_of(fragment: &[u8]) -> Result<Option<Marker>> {
    use litchi_core::xml::ReaderOrigin;
    let mut reader = NsReader::from_reader(fragment);
    let origin = ReaderOrigin::of(fragment);
    reader.config_mut().trim_text(true);
    let position = |reader: &NsReader<&[u8]>| {
        origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("chart anchor position overflow"))
    };
    let mut depth = 0_usize;
    let mut root_is_two_cell = false;
    let mut marker: Option<(bool, usize)> = None;
    let mut field: Option<String> = None;
    let mut values = [[0_i64; 4]; 2];
    let mut spans = [None, None];
    let mut prefix = String::new();
    loop {
        let start = position(&reader)?;
        let event = reader
            .read_event()
            .map_err(|error| invalid(format!("chart anchor XML: {error}")))?;
        let end = position(&reader)?;
        match event {
            Event::Start(element) => {
                let local = element.local_name();
                if depth == 0 {
                    root_is_two_cell = local.as_ref() == b"twoCellAnchor";
                } else if depth == 1 && matches!(local.as_ref(), b"from" | b"to") {
                    let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                    prefix = name
                        .split_once(':')
                        .map(|(p, _)| p.to_owned())
                        .unwrap_or_default();
                    marker = Some((local.as_ref() == b"to", start));
                } else if depth == 2 && marker.is_some() {
                    field = Some(String::from_utf8_lossy(local.as_ref()).into_owned());
                }
                depth += 1;
            },
            Event::Text(text) => {
                if let (Some((to, _)), Some(name)) = (marker, &field) {
                    let text = text
                        .decode()
                        .map_err(|error| invalid(format!("chart anchor text: {error}")))?;
                    let slot = match name.as_str() {
                        "col" => 0,
                        "colOff" => 1,
                        "row" => 2,
                        "rowOff" => 3,
                        _ => continue,
                    };
                    values[usize::from(to)][slot] = text
                        .trim()
                        .parse::<i64>()
                        .map_err(|_| invalid("chart anchor marker is not a number"))?;
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 2 {
                    field = None;
                } else if depth == 1
                    && let Some((to, begin)) = marker.take()
                {
                    spans[usize::from(to)] = Some(begin..end);
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let (Some(from), Some(to)) = (spans[0].clone(), spans[1].clone()) else {
        return Ok(None);
    };
    if !root_is_two_cell {
        return Ok(None);
    }
    let cell =
        |value: i64| u32::try_from(value).map_err(|_| invalid("chart anchor cell is out of range"));
    let [f, t] = values;
    Ok(Some(Marker {
        anchor: Anchor {
            from_col: cell(f[0])?,
            from_col_offset: f[1],
            from_row: cell(f[2])?,
            from_row_offset: f[3],
            to_col: cell(t[0])?,
            to_col_offset: t[1],
            to_row: cell(t[2])?,
            to_row_offset: t[3],
        },
        from,
        to,
        prefix,
    }))
}

fn marker_xml(
    prefix: &str,
    element: &str,
    col: u32,
    col_offset: i64,
    row: u32,
    row_offset: i64,
) -> String {
    let q = |local: &str| {
        if prefix.is_empty() {
            local.to_owned()
        } else {
            format!("{prefix}:{local}")
        }
    };
    format!(
        "<{e}><{c}>{col}</{c}><{co}>{col_offset}</{co}><{r}>{row}</{r}><{ro}>{row_offset}</{ro}></{e}>",
        e = q(element),
        c = q("col"),
        co = q("colOff"),
        r = q("row"),
        ro = q("rowOff"),
    )
}

/// Check that an anchor lies on the worksheet and does not run backwards.
///
/// # Errors
///
/// Returns [`Error::Invalid`] for any other anchor.
pub fn validate_anchor(anchor: &Anchor) -> Result<()> {
    if anchor.to_row < anchor.from_row || anchor.to_col < anchor.from_col {
        return Err(invalid("chart anchor cannot be descending"));
    }
    if anchor.to_row >= 1_048_576 || anchor.to_col >= 16_384 {
        return Err(invalid("chart anchor exceeds the worksheet bounds"));
    }
    if [
        anchor.from_col_offset,
        anchor.from_row_offset,
        anchor.to_col_offset,
        anchor.to_row_offset,
    ]
    .iter()
    .any(|offset| *offset < 0)
    {
        return Err(invalid("chart anchor offsets cannot be negative"));
    }
    Ok(())
}

/// The first unused part name `{prefix}{N}{suffix}`.
///
/// # Errors
///
/// Returns [`Error::Invalid`] when no number is free.
pub fn free_name(package: &OpcPackage, prefix: &str, suffix: &str) -> Result<PackURI> {
    for index in 1_u32..=1_000_000 {
        let candidate = PackURI::new(format!("{prefix}{index}{suffix}"))
            .map_err(|error| invalid(error.to_string()))?;
        if package.part_metadata(&candidate).is_none() {
            return Ok(candidate);
        }
    }
    Err(invalid("no free part name is left"))
}

fn anchor_xml(
    anchor: &Anchor,
    id: u32,
    name: &str,
    relationship_id: &str,
    extended: bool,
) -> String {
    use litchi_core::xml::escape_xml;
    let (uri, prefix) = if extended {
        (chartex::GRAPHIC_DATA_URI, "cx")
    } else {
        (
            "http://schemas.openxmlformats.org/drawingml/2006/chart",
            "c",
        )
    };
    format!(
        concat!(
            r#"<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
            "<xdr:from><xdr:col>{fc}</xdr:col><xdr:colOff>{fco}</xdr:colOff><xdr:row>{fr}</xdr:row><xdr:rowOff>{fro}</xdr:rowOff></xdr:from>",
            "<xdr:to><xdr:col>{tc}</xdr:col><xdr:colOff>{tco}</xdr:colOff><xdr:row>{tr}</xdr:row><xdr:rowOff>{tro}</xdr:rowOff></xdr:to>",
            r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"#,
            r#"<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>"#,
            r#"<a:graphic><a:graphicData uri="{uri}">"#,
            r#"<{prefix}:chart xmlns:{prefix}="{uri}" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rel}"/>"#,
            "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
        ),
        fc = anchor.from_col,
        fco = anchor.from_col_offset,
        fr = anchor.from_row,
        fro = anchor.from_row_offset,
        tc = anchor.to_col,
        tco = anchor.to_col_offset,
        tr = anchor.to_row,
        tro = anchor.to_row_offset,
        uri = uri,
        prefix = prefix,
        id = id,
        name = escape_xml(name),
        rel = escape_xml(relationship_id),
    )
}

/// The two-cell anchor of a frame, or `None` for another kind of anchor.
///
/// # Errors
///
/// Returns [`Error::Invalid`] for malformed markup.
pub fn anchor_of(drawing: &[u8], frame: &Frame) -> Result<Option<Anchor>> {
    Ok(marker_of(&drawing[frame.anchor.clone()])?.map(|marker| marker.anchor))
}

/// The drawing part with the cells and offsets of a frame's two-cell anchor
/// replaced; `None` when it already has them.
///
/// # Errors
///
/// Returns [`Error::Invalid`] for an invalid anchor or a chart placed by a
/// one-cell or absolute anchor.
pub fn move_frame(drawing: &[u8], frame: &Frame, anchor: &Anchor) -> Result<Option<Vec<u8>>> {
    validate_anchor(anchor)?;
    let marker = marker_of(&drawing[frame.anchor.clone()])?
        .ok_or_else(|| invalid("only a two-cell chart anchor can be moved"))?;
    if marker.anchor == *anchor {
        return Ok(None);
    }
    let from = marker_xml(
        &marker.prefix,
        "from",
        anchor.from_col,
        anchor.from_col_offset,
        anchor.from_row,
        anchor.from_row_offset,
    );
    let to = marker_xml(
        &marker.prefix,
        "to",
        anchor.to_col,
        anchor.to_col_offset,
        anchor.to_row,
        anchor.to_row_offset,
    );
    let base = frame.anchor.start;
    let mut bytes = drawing.to_vec();
    // The `to` marker follows the `from` one: replace it first.
    bytes.splice(base + marker.to.start..base + marker.to.end, to.bytes());
    bytes.splice(
        base + marker.from.start..base + marker.from.end,
        from.bytes(),
    );
    Ok(Some(bytes))
}

/// A chart to place on a worksheet.
#[derive(Debug, Clone, Copy)]
pub struct NewFrame<'a> {
    /// Where the frame sits.
    pub anchor: &'a Anchor,
    /// The frame's `cNvPr/@name`.
    pub name: &'a str,
    /// The chart part's markup.
    pub xml: &'a [u8],
    /// Whether the markup is an extended chart, as [`validate`] tells.
    pub extended: bool,
}

/// Validate the markup of a chart part of at most `maximum` bytes; `true`
/// for an extended (`cx:chartSpace`) one.
///
/// # Errors
///
/// Returns [`Error::Drawing`] for markup that is not a chart.
pub fn validate(xml: &[u8], maximum: usize) -> Result<bool> {
    let mut limits = litchi_drawingml::chart::Limits::DEFAULT;
    limits.max_input_bytes = maximum.min(limits.max_input_bytes);
    limits.max_output_bytes = maximum.min(limits.max_output_bytes);
    if chartex::is_chartex(xml) {
        chartex::read(xml, &limits)?;
        return Ok(true);
    }
    litchi_drawingml::chart::reader::read(xml, &limits)?;
    Ok(false)
}

/// Append a frame and its chart part to a drawing; an extended
/// (`cx:chartSpace`) chart also gets its style and color parts. Returns the
/// relationship the frame names. The names of the new parts go to `added`,
/// and `inventory` then describes the drawing with the new frame.
///
/// # Errors
///
/// Returns an error for a missing drawing part or when no shape id or part
/// name is left. The package may then hold some of the new parts.
pub fn insert(
    package: &mut OpcPackage,
    drawing: &PackURI,
    frame: &NewFrame<'_>,
    inventory: &mut Inventory,
    added: &mut Vec<PackURI>,
) -> Result<String> {
    let &NewFrame {
        anchor,
        name,
        xml,
        extended,
    } = frame;
    let (stem, content_type, relationship_type) = if extended {
        (
            "/xl/charts/chartEx",
            chartex::CONTENT_TYPE,
            chartex::RELATIONSHIP_TYPE,
        )
    } else {
        ("/xl/charts/chart", ct::DML_CHART, rt::CHART)
    };
    let chart = free_name(package, stem, ".xml")?;
    let mut chart_part = BlobPart::new(chart.clone(), content_type.to_owned(), xml.to_vec());
    if extended {
        // An extended chart needs its style and color companions.
        for (stem, content_type, relationship_type, bytes) in [
            (
                "/xl/charts/style",
                chartex::STYLE_CONTENT_TYPE,
                chartex::STYLE_RELATIONSHIP_TYPE,
                chartex::style_xml(),
            ),
            (
                "/xl/charts/colors",
                chartex::COLORS_CONTENT_TYPE,
                chartex::COLORS_RELATIONSHIP_TYPE,
                chartex::colors_xml(),
            ),
        ] {
            let companion = free_name(package, stem, ".xml")?;
            chart_part.relate_to(&companion.relative_ref(chart.base_uri()), relationship_type);
            package.add_part(Box::new(BlobPart::new(
                companion.clone(),
                content_type.to_owned(),
                bytes,
            )));
            added.push(companion);
        }
    }
    package.add_part(Box::new(chart_part));
    let target = chart.relative_ref(drawing.base_uri());
    added.push(chart);
    let part = package.get_part_mut(drawing)?;
    let relationship_id = part.relate_to(&target, relationship_type);
    let id = inventory
        .max_id
        .checked_add(1)
        .ok_or_else(|| invalid("drawing shape ids are exhausted"))?;
    let fragment = anchor_xml(anchor, id, name, &relationship_id, extended);
    let mut bytes = part.blob().to_vec();
    let start = inventory.root_close;
    bytes.splice(start..start, fragment.bytes());
    part.set_blob(bytes);
    inventory.max_id = id;
    inventory.root_close = start + fragment.len();
    inventory.frames.push(Frame {
        anchor: start..inventory.root_close,
        relationship_id: relationship_id.clone(),
    });
    Ok(relationship_id)
}

/// Take a frame, its relationship and its chart part out of a package, with
/// the parts only that chart refers to. The names of the parts taken out go
/// to `removed`.
///
/// # Errors
///
/// Returns an error for a missing part.
pub fn detach(
    package: &mut OpcPackage,
    drawing: &PackURI,
    frame: &Frame,
    chart: PackURI,
    removed: &mut Vec<PackURI>,
) -> Result<()> {
    let part = package.get_part_mut(drawing)?;
    let mut bytes = part.blob().to_vec();
    bytes.drain(frame.anchor.clone());
    part.set_blob(bytes);
    part.rels_mut().remove(&frame.relationship_id);
    let mut names = vec![chart];
    let mut position = 0;
    while let Some(name) = names.get(position).cloned() {
        position += 1;
        if package
            .inbound(&name)
            .excluding(litchi_opc::Exclude::Owners(&[&name]))
            .any()
        {
            continue;
        }
        let part = package.get_part(&name)?;
        let stored = part.partname().clone();
        let targets: Vec<PackURI> = part
            .rels()
            .iter()
            .filter(|relationship| !relationship.is_external())
            .filter_map(|relationship| relationship.target_partname().ok())
            .collect();
        package.remove_part(&stored);
        removed.push(stored);
        names.extend(targets);
    }
    Ok(())
}
