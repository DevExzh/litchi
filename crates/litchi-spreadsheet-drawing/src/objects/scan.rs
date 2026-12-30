//! Inventory of worksheet drawing anchors.
use super::{
    Align, Color, Element, ElementKind, Error, Event, Fill, LimitKind, Limits, Line, Marker,
    MarkerScan, Placement, PresetDash, Result, SCHEME_COLORS, Underline, VerticalAlign, attribute,
    canonical, decorative, entity, flag, invalid, object_kind, picture, relationship_attribute,
};
use quick_xml::events::BytesStart;

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Svg {
    pub(super) id: String,
    pub(super) target: Option<litchi_opc::PackURI>,
}

// Take the first value of each field in one pass, even when the tag
// contains other qualified names with the same local spelling.
fn fields(tag: &BytesStart<'_>, keys: [&[u8]; 4]) -> [Option<String>; 4] {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    let mut result: [Option<String>; 4] = Default::default();
    for attr in tag.unchecked_attributes().flatten() {
        let name = attr.key.local_name();
        if let Some(i) = keys.iter().position(|key| *key == name.as_ref())
            && result[i].is_none()
        {
            result[i] = Some(super::decoded(&attr.value));
        }
    }
    result
}

/// Scan a drawing part's top-level anchors. Names are matched by local name
/// under the `SpreadsheetDrawing` and `DrawingML` vocabularies.
pub(super) fn scan<C: Color>(xml: &[u8], limits: Limits) -> Result<(Vec<Element<C>>, usize, u32)> {
    inventory(xml, limits, None)
}

pub(super) fn inventory<C: Color>(
    xml: &[u8],
    limits: Limits,
    source: Option<&super::DrawingSource>,
) -> Result<(Vec<Element<C>>, usize, u32)> {
    limits.drawing_bytes(xml.len())?;
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut stack: Vec<BytesStart<'_>> = Vec::new();
    let mut paints = picture::source::Cache::default();
    let mut elements = Vec::new();
    let mut current: Option<Element<C>> = None;
    let mut anchor_start = 0;
    let mut markers: [MarkerScan; 2] = Default::default();
    let mut marker_slot = None::<usize>;
    let mut marker_field = None::<usize>;
    let mut extent = None::<(i64, i64)>;
    let mut position = None::<(i64, i64)>;
    let mut max_id = 0_u32;
    let mut root_close = None;
    let mut paragraphs: Vec<String> = Vec::new();
    let mut in_text = false;
    let mut first_run = true;
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .unwrap_or(usize::MAX);
        let event = reader
            .read_event()
            .map_err(|error| invalid(format!("drawing markup: {error}")))?;
        let end = origin
            .offset(reader.buffer_position())
            .unwrap_or(usize::MAX);
        let empty = matches!(event, Event::Empty(_));
        if let Event::Start(element) | Event::Empty(element) = event {
            let local = element.local_name();
            let local = local.as_ref();
            let depth = stack.len();
            if depth == 1 {
                anchor_start = start;
                markers = Default::default();
                extent = None;
                position = None;
                if empty {
                    elements.push(Element::new(ElementKind::Other, start..end));
                }
            }
            if depth == 2 {
                match local {
                    b"from" => marker_slot = Some(0),
                    b"to" => marker_slot = Some(1),
                    b"ext" => {
                        extent = coordinates(&element, b"cx", b"cy");
                    },
                    b"pos" => {
                        position = coordinates(&element, b"x", b"y");
                    },
                    b"clientData" => {},
                    object => {
                        if current.is_none()
                            && let Some(kind) = object_kind(object)
                        {
                            current = Some(Element::new(kind, anchor_start..anchor_start));
                            paragraphs.clear();
                            first_run = true;
                        }
                    },
                }
            }
            if depth == 3 && marker_slot.is_some() {
                marker_field = match local {
                    b"col" => Some(0),
                    b"colOff" => Some(1),
                    b"row" => Some(2),
                    b"rowOff" => Some(3),
                    _ => None,
                };
            }
            if let Some(object) = current.as_mut()
                && depth >= 3
                // Only a group's own properties, not its children's.
                && (object.kind != ElementKind::Group || depth <= 4)
            {
                let own = true;
                match local {
                    // An embedded worksheet object has a hidden shape inside the
                    // compatibility choice. Its VML shape id identifies its owner.
                    b"compatExt"
                        if depth == 9
                            && object.kind == ElementKind::Other
                            && stack[1].local_name().as_ref() == b"AlternateContent"
                            && stack[2].local_name().as_ref() == b"Choice"
                            && stack[6].local_name().as_ref() == b"cNvPr"
                            && flag(attribute(&stack[6], b"hidden"))
                            && let Some(id) = attribute(&stack[6], b"id")
                            && attribute(&element, b"spid")
                                .as_deref()
                                .and_then(|v| v.strip_prefix("_x0000_s"))
                                == Some(id.as_str()) =>
                    {
                        object.id = id.parse().ok();
                    },
                    b"slicer"
                        if depth == 7
                            && object.kind == ElementKind::Other
                            && stack[2].local_name().as_ref() == b"AlternateContent"
                            && stack[3].local_name().as_ref() == b"Choice"
                            && stack[4].local_name().as_ref() == b"graphicFrame"
                            && stack[6].local_name().as_ref() == b"graphicData"
                            && attribute(&stack[6], b"uri").as_deref()
                                == Some(
                                    "http://schemas.microsoft.com/office/drawing/2010/slicer",
                                ) =>
                    {
                        object.slicer_frame = true;
                    },
                    b"cNvPr" if depth == 4 => {
                        let [id, name, description, title] =
                            fields(&element, [b"id", b"name", b"descr", b"title"]);
                        object.id = id.and_then(|id| id.parse().ok());
                        object.name = name;
                        object.description = description;
                        object.title = title;
                        if let Some(id) = object.id {
                            max_id = max_id.max(id);
                        }
                    },
                    b"hlinkClick"
                        if depth == 5
                            && matches!(object.kind, ElementKind::Picture | ElementKind::Shape) =>
                    {
                        object.link = picture::click_id(&element);
                    },
                    b"hlinkClick" if depth == 5 => {
                        object.link = relationship_attribute(&element, b"id");
                    },
                    b"effectLst" | b"gradFill"
                        if depth == 4
                            && stack[3].local_name().as_ref() == b"spPr"
                            && matches!(object.kind, ElementKind::Picture | ElementKind::Shape) =>
                    {
                        if C::READ_EFFECTS {
                            paints.begin(start, local == b"gradFill");
                        }
                    },
                    b"decorative" => {
                        object.decorative = decorative(&element);
                    },
                    b"srcRect" if depth == 4 && stack[3].local_name().as_ref() == b"blipFill" => {
                        object.crop = picture::read_crop(&element).ok().flatten();
                    },
                    b"alphaModFix"
                        if depth == 5
                            && stack[3].local_name().as_ref() == b"blipFill"
                            && stack[4].local_name().as_ref() == b"blip" =>
                    {
                        object.opacity = picture::read_opacity(&element);
                    },
                    b"xfrm" if depth == 4 && own => {
                        (object.rotation, object.flip_h, object.flip_v) = transform(&element);
                    },
                    b"prstGeom" if depth == 4 => {
                        object.geometry = attribute(&element, b"prst");
                    },
                    b"noFill"
                        if depth == 4
                            && stack
                                .get(3)
                                .is_some_and(|n| n.local_name().as_ref() == b"spPr") =>
                    {
                        object.fill = Some(Fill::None);
                    },
                    // Effects and gradient stops are decoded by the paint reader.
                    b"srgbClr"
                        if stack
                            .last()
                            .is_some_and(|t| t.local_name().as_ref() == b"solidFill") =>
                    {
                        let color = attribute(&element, b"val").and_then(|v| C::from_hex(&v));
                        let grand = stack.len().checked_sub(2).and_then(|at| stack.get(at));
                        if let Some(color) = color {
                            match (grand.map(|e| e.local_name().into_inner()), depth) {
                                (Some(b"spPr"), 5) => {
                                    object.fill = Some(Fill::Solid(color));
                                },
                                (Some(b"ln"), 6) => {
                                    if let Some(Line::Solid { color: slot, .. }) =
                                        object.line.as_mut()
                                    {
                                        *slot = color;
                                    }
                                },
                                (Some(b"rPr"), _) if first_run => {
                                    object.font.color = Some(color);
                                },
                                _ => {},
                            }
                        }
                    },
                    b"schemeClr"
                        if depth == 5
                            && stack
                                .get(3)
                                .is_some_and(|n| n.local_name().as_ref() == b"spPr")
                            && stack
                                .last()
                                .is_some_and(|n| n.local_name().as_ref() == b"solidFill") =>
                    {
                        if let Some(name) = attribute(&element, b"val")
                            .and_then(|value| canonical(SCHEME_COLORS, &value))
                        {
                            object.fill = Some(Fill::Scheme(name));
                        }
                    },
                    b"prstDash"
                        if depth == 5
                            && stack
                                .last()
                                .is_some_and(|n| n.local_name().as_ref() == b"ln") =>
                    {
                        if let Some(Line::Solid { dash, .. }) = object.line.as_mut() {
                            *dash = attribute(&element, b"val")
                                .and_then(|value| PresetDash::from_token_ignore_case(&value));
                        }
                    },
                    b"ln" if depth == 4 => {
                        let width = attribute(&element, b"w").and_then(|w| w.parse().ok());
                        object.line = Some(Line::Solid {
                            color: C::BLACK,
                            width,
                            dash: None,
                        });
                    },
                    b"noFill"
                        if depth == 5
                            && stack
                                .last()
                                .is_some_and(|n| n.local_name().as_ref() == b"ln") =>
                    {
                        object.line = Some(Line::None);
                    },
                    b"blip" => {
                        object.embed =
                            relationship_attribute(&element, b"embed").map(String::into_boxed_str)
                    },
                    b"svgBlip"
                        if depth == 7
                            && object.kind == ElementKind::Picture
                            && stack[3].local_name().as_ref() == b"blipFill"
                            && stack[4].local_name().as_ref() == b"blip"
                            && stack[5].local_name().as_ref() == b"extLst"
                            && stack[6].local_name().as_ref() == b"ext"
                            && attribute(&stack[6], b"uri").is_some_and(|s| {
                                s.eq_ignore_ascii_case("{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
                            }) =>
                    {
                        object.svg = relationship_attribute(&element, b"embed")
                            .map(|id| Box::new(Svg { id, target: None }));
                    },
                    b"bodyPr" => {
                        object.valign = body_properties(&element, &mut object.margin);
                    },
                    b"p" if stack
                        .last()
                        .is_some_and(|n| n.local_name().as_ref() == b"txBody") =>
                    {
                        paragraphs.push(String::new());
                    },
                    b"pPr" if paragraphs.len() == 1 => {
                        object.align = attribute(&element, b"algn").and_then(|v| Align::parse(&v));
                    },
                    b"rPr" if first_run => {
                        let run = run_properties(&element);
                        object.font.bold = run.bold;
                        object.font.italic = run.italic;
                        object.font.underline = run.underline;
                        object.font.size = run.size;
                    },
                    b"latin"
                        if first_run
                            && stack
                                .last()
                                .is_some_and(|n| n.local_name().as_ref() == b"rPr") =>
                    {
                        object.font.name = attribute(&element, b"typeface");
                    },
                    b"t" if !empty => in_text = true,
                    _ => {},
                }
            }
            if !empty {
                stack.push(element);
            }
            continue;
        }
        match event {
            Event::Text(text) if in_text => {
                if let Some(paragraph) = paragraphs.last_mut() {
                    let raw = String::from_utf8_lossy(text.as_ref());
                    let value = quick_xml::escape::unescape(&raw);
                    paragraph.push_str(value.as_deref().unwrap_or(&raw));
                }
            },
            Event::Text(text) if marker_field.is_some() => {
                if let (Some(slot), Some(field)) = (marker_slot, marker_field) {
                    markers[slot].values[field] = marker_value(text.as_ref());
                }
            },
            Event::GeneralRef(reference) if in_text => {
                if let (Some(paragraph), Some(value)) =
                    (paragraphs.last_mut(), entity(reference.as_ref()))
                {
                    paragraph.push_str(&value);
                }
            },
            Event::End(_) => {
                if C::READ_EFFECTS
                    && stack.len() == 4
                    && let Some(paint) = paints.finish(&stack, xml, start, source)
                    && let Some(object) = current.as_mut()
                {
                    object.paint = Some(paint);
                }
                let closed = stack.pop();
                let local = closed
                    .as_ref()
                    .map(|t| t.local_name().into_inner())
                    .unwrap_or_default();
                let depth = stack.len();
                if local == b"t" {
                    in_text = false;
                }
                if local == b"r" && current.is_some() {
                    first_run = false;
                }
                if depth == 3 {
                    marker_field = None;
                }
                if depth == 2 && (local == b"from" || local == b"to") {
                    marker_slot = None;
                }
                if depth == 1 {
                    let mut object = current
                        .take()
                        .unwrap_or_else(|| Element::new(ElementKind::Other, 0..0));
                    object.span = anchor_start..end;
                    object.placement = placement(local, &markers, extent, position);
                    if object.kind == ElementKind::Shape && !paragraphs.is_empty() {
                        let text = paragraphs.join("\n");
                        object.text = Some(text);
                    }
                    let next = elements.len().checked_add(1).ok_or_else(|| {
                        Error::limit(LimitKind::Elements, usize::MAX, limits.max_elements)
                    })?;
                    limits.elements(next)?;
                    elements.push(object);
                }
                if depth == 0 {
                    root_close = Some(start);
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let root_close = root_close.ok_or_else(|| invalid("the drawing part has no closed root"))?;
    Ok((elements, root_close, max_id))
}

// The inventory is specialized for each host color type. Keep the
// color-independent anchor and text decoders shared across those scans.
#[inline(never)]
fn marker_value(text: &[u8]) -> i64 {
    String::from_utf8_lossy(text).trim().parse().unwrap_or(0)
}

#[inline(never)]
fn coordinates(tag: &BytesStart<'_>, x: &[u8], y: &[u8]) -> Option<(i64, i64)> {
    Some((
        attribute(tag, x)?.parse().ok()?,
        attribute(tag, y)?.parse().ok()?,
    ))
}

#[inline(never)]
fn transform(element: &BytesStart<'_>) -> (Option<f64>, bool, bool) {
    let rotation = attribute(element, b"rot")
        .and_then(|rot| rot.parse::<f64>().ok())
        .map(|rot| rot / 60_000.0);
    let flip_h = flag(attribute(element, b"flipH"));
    let flip_v = flag(attribute(element, b"flipV"));
    (rotation, flip_h, flip_v)
}

#[inline(never)]
fn placement(
    local: &[u8],
    markers: &[MarkerScan; 2],
    extent: Option<(i64, i64)>,
    position: Option<(i64, i64)>,
) -> Option<Placement> {
    let marker = |scan: &MarkerScan| Marker {
        col: u32::try_from(scan.values[0]).unwrap_or(0),
        col_offset: scan.values[1],
        row: u32::try_from(scan.values[2]).unwrap_or(0),
        row_offset: scan.values[3],
    };
    match local {
        b"twoCellAnchor" => Some(Placement::TwoCell {
            from: marker(&markers[0]),
            to: marker(&markers[1]),
        }),
        b"oneCellAnchor" => extent.map(|(cx, cy)| Placement::OneCell {
            from: marker(&markers[0]),
            cx,
            cy,
        }),
        b"absoluteAnchor" => position
            .zip(extent)
            .map(|((x, y), (cx, cy))| Placement::Absolute { x, y, cx, cy }),
        _ => None,
    }
}

#[inline(never)]
fn body_properties(
    element: &BytesStart<'_>,
    margin: &mut Option<[i64; 4]>,
) -> Option<VerticalAlign> {
    let valign = attribute(element, b"anchor").and_then(|value| VerticalAlign::parse(&value));
    let insets = fields(element, [b"lIns", b"tIns", b"rIns", b"bIns"])
        .map(|raw| raw.and_then(|v| v.parse::<i64>().ok()));
    if insets.iter().any(Option::is_some) {
        // The schema defaults: 0.1in left and right, 0.05in
        // top and bottom.
        let defaults = [91_440, 45_720, 91_440, 45_720];
        *margin = Some([0, 1, 2, 3].map(|side| insets[side].unwrap_or(defaults[side])));
    }
    valign
}

struct RunProperties {
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<Underline>,
    size: Option<f64>,
}

#[inline(never)]
fn run_properties(element: &BytesStart<'_>) -> RunProperties {
    let [bold, italic, underline, size] = fields(element, [b"b", b"i", b"u", b"sz"]);
    RunProperties {
        bold: bold.map(|v| v == "1" || v == "true"),
        italic: italic.map(|v| v == "1" || v == "true"),
        underline: underline
            .and_then(|value| Underline::from_dml(&value).ok())
            .filter(|underline| *underline != Underline::None),
        size: size.and_then(|v| v.parse::<f64>().ok()).map(|v| v / 100.0),
    }
}
