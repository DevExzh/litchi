//! Direct drawing properties in a selected PresentationML scene.

use crate::{Error, Result};
use litchi_drawingml::text::{Anchor, Autofit, Coordinate32, Direction, Wrap};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::borrow::Cow;

/// A directly authored fill choice projected for a shape outline, shape or slide.
#[derive(Clone)]
#[non_exhaustive]
pub enum Paint {
    /// Explicit no-fill.
    None,
    /// Solid DrawingML color, retaining its base and color transforms.
    Solid(litchi_drawingml::color::Value),
}

/// A local text frame, outline or picture property.
#[derive(Clone, Debug, PartialEq)]
#[non_exhaustive]
pub enum Attribute {
    /// Vertical anchoring.
    Anchor(Anchor),
    /// Text body orientation.
    Direction(Direction),
    /// Line wrapping in the text frame.
    Wrap(Wrap),
    /// Number of text columns.
    Columns(i64),
    /// Left, top, right and bottom insets. Omitted sides take their DrawingML defaults.
    Insets([Coordinate32; 4]),
    /// Text autofit choice.
    Autofit(Autofit),
    /// Normal autofit font scale in percent.
    FontScale(f64),
    /// Normal autofit line space reduction in percent.
    LineReduction(f64),
    /// Native line cap token.
    LineCap(String),
    /// Compound stroke token.
    Compound(String),
    /// Stroke alignment token.
    LineAlignment(String),
    /// Stroke join token.
    Join(&'static str),
    /// Miter limit in thousandths of a percent.
    MiterLimit(i64),
    /// Start arrowhead type.
    HeadEnd(String),
    /// End arrowhead type.
    TailEnd(String),
    /// Preset stroke dash token.
    Dash(String),
    /// Blip compression state.
    Compression(String),
    /// Picture opacity as a fraction of one.
    Opacity(f64),
    /// Picture brightness adjustment in percent.
    Brightness(f64),
    /// Picture contrast adjustment in percent.
    Contrast(f64),
}

/// Local drawing properties, in the namespace scope of the original part.
#[derive(Default, Clone)]
pub struct Appearance {
    /// Direct solid fill or no-fill of the shape or slide background.
    pub fill: Option<Paint>,
    /// Direct solid fill or no-fill of the outline.
    pub line: Option<Paint>,
    /// Outline width in EMU.
    pub line_width: Option<i64>,
    /// Preset geometry token, or `custom` for an explicit custom geometry.
    pub geometry: Option<String>,
    /// Percent cropped from each of the left, top, right and bottom edges.
    /// An omitted edge in a stated rectangle reads as zero.
    pub crop: Option<[Option<f64>; 4]>,
    /// Directly authored properties, in source order.
    pub attributes: Vec<Attribute>,
}

fn malformed(message: impl std::fmt::Display) -> Error {
    Error::Xml(message.to_string())
}

fn attr(tag: &BytesStart<'_>, key: &[u8]) -> Result<Option<String>> {
    tag.try_get_attribute(key)
        .map_err(malformed)?
        .map(|value| {
            value
                .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, tag.decoder())
                .map(Cow::into_owned)
                .map_err(malformed)
        })
        .transpose()
}

#[derive(Clone, Copy, PartialEq)]
enum Part {
    Root,
    SlideData,
    Background,
    BackgroundProps,
    ShapeProps,
    Line,
    Fill,
    LineFill,
    PictureFill,
    Blip,
    TextBody,
    TextFrame,
    Other,
}

impl Appearance {
    /// Inspect one shape, using its retained namespace bindings.
    ///
    /// # Errors
    ///
    /// Returns a typed error for malformed XML or a source or color limit.
    pub fn of_shape(shape: super::Shape<'_>) -> Result<Self> {
        Self::read(&shape.self_contained_xml()?)
    }

    /// Inspect the direct background of an owned slide, layout or master.
    ///
    /// # Errors
    ///
    /// Returns a typed error for malformed XML or a source or color limit.
    pub fn of_scene(scene: &super::owned::Scene) -> Result<Self> {
        Self::read(super::owned::raw::xml(scene))
    }

    fn read(xml: &[u8]) -> Result<Self> {
        use litchi_ooxml_common::xml::{DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE};
        let mut result = Self::default();
        let mut reader = NsReader::from_reader(xml);
        let origin = litchi_core::xml::ReaderOrigin::of(xml);
        let mut stack = Vec::new();
        loop {
            let start = reader.buffer_position();
            let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
            let open = matches!(event, Event::Start(_));
            let tag = match event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::End(_) => {
                    stack.pop();
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let local = tag.local_name();
            let pml = matches!(
                &ns,
                ResolveResult::Bound(Namespace(
                    b"http://schemas.openxmlformats.org/presentationml/2006/main"
                        | b"http://purl.oclc.org/ooxml/presentationml/main"
                ))
            );
            let dml = matches!(&ns, ResolveResult::Bound(Namespace(uri)) if *uri == DRAWINGML_NAMESPACE || *uri == STRICT_DRAWINGML_NAMESPACE);
            let child = match (stack.last().copied(), local.as_ref()) {
                (None, _) => Part::Root,
                (Some(Part::Root), b"txBody") if pml => Part::TextBody,
                (Some(Part::TextBody), b"bodyPr") if dml => {
                    let props = &mut result.attributes;
                    if let Some(v) = attr(&tag, b"anchor")?.and_then(|s| s.parse().ok()) {
                        props.push(Attribute::Anchor(v));
                    }
                    if let Some(v) = attr(&tag, b"vert")?.and_then(|s| s.parse().ok()) {
                        props.push(Attribute::Direction(v));
                    }
                    if let Some(v) = attr(&tag, b"wrap")?.and_then(|s| s.parse().ok()) {
                        props.push(Attribute::Wrap(v));
                    }
                    if let Some(v) = attr(&tag, b"numCol")?.and_then(|s| s.parse().ok()) {
                        props.push(Attribute::Columns(v));
                    }
                    let mut sides = [91_440, 45_720, 91_440, 45_720].map(Coordinate32::emu);
                    let mut stated = false;
                    for (side, key) in sides.iter_mut().zip([b"lIns", b"tIns", b"rIns", b"bIns"]) {
                        if let Some(v) = attr(&tag, key)? {
                            *side = v.parse().map_err(malformed)?;
                            stated = true;
                        }
                    }
                    if stated {
                        props.push(Attribute::Insets(sides));
                    }
                    Part::TextFrame
                },
                (Some(Part::TextFrame), kind @ (b"noAutofit" | b"spAutoFit" | b"normAutofit"))
                    if dml =>
                {
                    result.attributes.push(Attribute::Autofit(match kind {
                        b"noAutofit" => Autofit::None,
                        b"spAutoFit" => Autofit::Shape,
                        _ => Autofit::Normal,
                    }));
                    for (key, ctor) in [
                        (
                            b"fontScale".as_slice(),
                            Attribute::FontScale as fn(f64) -> Attribute,
                        ),
                        (b"lnSpcReduction", Attribute::LineReduction),
                    ] {
                        if let Some(v) = attr(&tag, key)? {
                            result.attributes.push(ctor(percentage(&v)?));
                        }
                    }
                    Part::Other
                },
                (Some(Part::Root), b"spPr") if pml => Part::ShapeProps,
                (Some(Part::Root), b"blipFill") if pml => Part::PictureFill,
                (Some(Part::Root), b"cSld") if pml => Part::SlideData,
                (Some(Part::SlideData), b"bg") if pml => Part::Background,
                (Some(Part::Background), b"bgPr") if pml => Part::BackgroundProps,
                (Some(Part::ShapeProps | Part::BackgroundProps), b"solidFill") if dml => Part::Fill,
                (Some(Part::Line), b"solidFill") if dml => Part::LineFill,
                (Some(Part::ShapeProps | Part::BackgroundProps), b"noFill") if dml => {
                    result.fill = Some(Paint::None);
                    Part::Other
                },
                (Some(Part::Line), b"noFill") if dml => {
                    result.line = Some(Paint::None);
                    Part::Other
                },
                (Some(Part::ShapeProps), b"ln") if dml => {
                    for (key, ctor) in [
                        (
                            b"cap".as_slice(),
                            Attribute::LineCap as fn(String) -> Attribute,
                        ),
                        (b"cmpd", Attribute::Compound),
                        (b"algn", Attribute::LineAlignment),
                    ] {
                        if let Some(v) = attr(&tag, key)? {
                            result.attributes.push(ctor(v));
                        }
                    }
                    result.line_width = attr(&tag, b"w")?
                        .and_then(|value| value.parse::<i64>().ok())
                        .filter(|width| (0..=20_116_800).contains(width));
                    Part::Line
                },
                (Some(Part::Line), join @ (b"round" | b"bevel" | b"miter")) if dml => {
                    result.attributes.push(Attribute::Join(match join {
                        b"miter" => "miter",
                        b"bevel" => "bevel",
                        _ => "round",
                    }));
                    if join == b"miter"
                        && let Some(n) = attr(&tag, b"lim")?.and_then(|v| {
                            if let Some(pct) = v.strip_suffix('%') {
                                let n = pct.parse::<f64>().ok()? * 1000.0;
                                (0.0..=f64::from(i32::MAX))
                                    .contains(&n)
                                    .then(|| n.round() as i64)
                            } else {
                                v.parse().ok()
                            }
                        })
                    {
                        result.attributes.push(Attribute::MiterLimit(n));
                    }
                    Part::Other
                },
                (Some(Part::Line), n @ (b"headEnd" | b"tailEnd" | b"prstDash")) if dml => {
                    let (key, ctor) = match n {
                        b"headEnd" => (
                            b"type".as_slice(),
                            Attribute::HeadEnd as fn(String) -> Attribute,
                        ),
                        b"tailEnd" => (
                            b"type".as_slice(),
                            Attribute::TailEnd as fn(String) -> Attribute,
                        ),
                        _ => (
                            b"val".as_slice(),
                            Attribute::Dash as fn(String) -> Attribute,
                        ),
                    };
                    if let Some(v) = attr(&tag, key)? {
                        result.attributes.push(ctor(v));
                    }
                    Part::Other
                },
                (Some(Part::ShapeProps), b"prstGeom") if dml => {
                    result.geometry = attr(&tag, b"prst")?;
                    Part::Other
                },
                (Some(Part::ShapeProps), b"custGeom") if dml => {
                    result.geometry = Some("custom".into());
                    Part::Other
                },
                (Some(Part::PictureFill), b"blip") if dml => {
                    if let Some(v) = attr(&tag, b"cstate")? {
                        result.attributes.push(Attribute::Compression(v));
                    }
                    Part::Blip
                },
                (Some(Part::Blip), local @ (b"alphaModFix" | b"lum")) if dml => {
                    if local == b"alphaModFix" {
                        if let Some(v) = attr(&tag, b"amt")?.and_then(|v| percentage(&v).ok()) {
                            result.attributes.push(Attribute::Opacity(v / 100.0));
                        }
                    } else {
                        for (key, ctor) in [
                            (
                                b"bright".as_slice(),
                                Attribute::Brightness as fn(f64) -> Attribute,
                            ),
                            (b"contrast", Attribute::Contrast),
                        ] {
                            if let Some(v) = attr(&tag, key)?.and_then(|v| percentage(&v).ok()) {
                                result.attributes.push(ctor(v));
                            }
                        }
                    }
                    Part::Other
                },
                (Some(Part::PictureFill), b"srcRect") if dml => {
                    let mut edges = [Some(0.0); 4];
                    for (edge, key) in edges.iter_mut().zip([b"l", b"t", b"r", b"b"]) {
                        if let Some(value) = attr(&tag, key)? {
                            *edge = percentage(&value).ok();
                        }
                    }
                    result.crop = Some(edges);
                    Part::Other
                },
                (Some(owner @ (Part::Fill | Part::LineFill)), _) if dml => {
                    if open {
                        reader.read_to_end(tag.name()).map_err(malformed)?;
                    }
                    let bounds = origin
                        .offset(start)
                        .zip(origin.offset(reader.buffer_position()));
                    let fragment = bounds
                        .and_then(|(a, b)| xml.get(a..b))
                        .ok_or_else(|| malformed("invalid DrawingML color span"))?;
                    let text = match litchi_drawingml::color::read(fragment, &Default::default()) {
                        Ok(color) => Some(Paint::Solid(color)),
                        Err(litchi_drawingml::Error::Invalid(_)) => None,
                        Err(error) => return Err(error.into()),
                    };
                    if owner == Part::Fill {
                        result.fill = text;
                    } else {
                        result.line = text;
                    }
                    continue;
                },
                _ => Part::Other,
            };
            if open {
                if child == Part::Other {
                    reader.read_to_end(tag.name()).map_err(malformed)?;
                } else {
                    stack.push(child);
                }
            }
        }
        Ok(result)
    }
}

fn percentage(s: &str) -> Result<f64> {
    let n = match s.strip_suffix('%') {
        Some(s) => s.parse::<f64>().map_err(malformed)?,
        None => f64::from(s.parse::<i32>().map_err(malformed)?) / 1000.0,
    };
    if n.is_finite() {
        Ok(n)
    } else {
        Err(malformed("non-finite drawing percentage"))
    }
}
