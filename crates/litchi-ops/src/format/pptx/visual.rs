//! Direct slide and shape properties in the selected PresentationML scene.

use super::super::spec::{SHAPE_PROPS, ShapeKey};
use crate::node::Value;
use crate::value::Length;
use crate::{Code, Error, Result};
use quick_xml::events::{BytesStart, Event};
use std::borrow::Cow;

fn malformed(message: impl std::fmt::Display) -> Error {
    Error::new(Code::CorruptFile, message.to_string()).with_format(litchi_core::FileFormat::Pptx)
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

use litchi_pptx::shape::appearance::{Appearance, Attribute};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

#[derive(Default)]
pub(super) struct Visual {
    pub(super) fill: Option<String>,
    pub(super) line: Option<String>,
    pub(super) width: Option<i64>,
    pub(super) geometry: Option<String>,
    crop: Option<[Option<f64>; 4]>,
    attributes: Vec<Attribute>,
    style: Option<Box<litchi_pptx::opened::ShapeStyle>>,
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
    Other,
}

pub(super) fn background(scene: &litchi_pptx::shape::owned::Scene) -> Result<Option<String>> {
    Ok(Visual::read(litchi_pptx::shape::owned::raw::xml(scene))?.fill)
}

impl Visual {
    pub(super) fn of_shape(shape: litchi_pptx::shape::Shape<'_>) -> Result<Self> {
        let xml = shape.self_contained_xml()?;
        let mut visual = Self::read(&xml)?;
        // Existing paint, geometry and crop reads above retain their errors.
        // Additional formatting must not invalidate that projection.
        visual.attributes = Appearance::attributes(&xml).unwrap_or_default();
        Ok(visual)
    }

    pub(super) fn read(xml: &[u8]) -> Result<Self> {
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
                (Some(Part::Root), b"spPr") if pml => {
                    if open {
                        result.style = Some(Box::new(litchi_pptx::opened::ShapeStyle::read_sppr(
                            &reader,
                        )));
                    }
                    Part::ShapeProps
                },
                (Some(Part::Root), b"blipFill") if pml => Part::PictureFill,
                (Some(Part::Root), b"cSld") if pml => Part::SlideData,
                (Some(Part::SlideData), b"bg") if pml => Part::Background,
                (Some(Part::Background), b"bgPr") if pml => Part::BackgroundProps,
                (Some(Part::ShapeProps | Part::BackgroundProps), b"solidFill") if dml => Part::Fill,
                (Some(Part::Line), b"solidFill") if dml => Part::LineFill,
                (Some(Part::ShapeProps | Part::BackgroundProps), b"noFill") if dml => {
                    result.fill = Some("none".into());
                    Part::Other
                },
                (Some(Part::Line), b"noFill") if dml => {
                    result.line = Some("none".into());
                    Part::Other
                },
                (Some(Part::ShapeProps), b"ln") if dml => {
                    result.width = attr(&tag, b"w")?
                        .and_then(|value| value.parse::<i64>().ok())
                        .filter(|width| (0..=20_116_800).contains(width));
                    Part::Line
                },
                (Some(Part::ShapeProps), b"prstGeom") if dml => {
                    result.geometry = attr(&tag, b"prst")?;
                    Part::Other
                },
                (Some(Part::ShapeProps), b"custGeom") if dml => {
                    result.geometry = Some("custom".into());
                    Part::Other
                },
                (Some(Part::PictureFill), b"srcRect") if dml => {
                    let mut edges = [Some(0.0); 4];
                    for (edge, key) in edges.iter_mut().zip([b"l", b"t", b"r", b"b"]) {
                        if let Some(value) = attr(&tag, key)? {
                            *edge = if let Some(percent) = value.strip_suffix('%') {
                                percent.parse::<f64>().ok().filter(|v| v.is_finite())
                            } else {
                                value.parse::<i32>().ok().map(|v| f64::from(v) / 1000.0)
                            };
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
                        Ok(color) => {
                            super::super::text::drawing_color(&color).map(|color| color.to_string())
                        },
                        Err(litchi_drawingml::Error::Invalid(_)) => None,
                        Err(error) => return Err(litchi_pptx::Error::from(error).into()),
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

    pub(super) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "fill" | "background" => self.fill.clone().map(|s| Value::Text(Cow::Owned(s))),
            "line" => self.line.clone().map(|s| Value::Text(Cow::Owned(s))),
            "geometry" | "shape" => self.geometry.clone().map(|s| Value::Text(Cow::Owned(s))),
            "lineWidth" => self.width.map(|v| Value::Length(Length::from_emu(v))),
            "crop" => {
                let [left, top, right, bottom] = self.crop?;
                let crop =
                    [left?, top?, right?, bottom?].map(|v| super::super::text::decimal(v, 3));
                Some(Value::Text(Cow::Owned(crop.join(","))))
            },
            "cropLeft" => Value::number(self.crop?[0]?),
            "cropTop" => Value::number(self.crop?[1]?),
            "cropRight" => Value::number(self.crop?[2]?),
            "cropBottom" => Value::number(self.crop?[3]?),
            _ => self.attributes.iter().find_map(|attr| attribute(key, attr)),
        }
    }

    pub(super) fn shape_value(&self, key: ShapeKey) -> Option<Value<'static>> {
        if key as usize >= ShapeKey::Opacity as usize {
            super::super::style::value(self.style.as_deref()?, key)
        } else {
            self.value(SHAPE_PROPS[key as usize].name)
        }
    }
}

fn attribute(key: &str, a: &Attribute) -> Option<Value<'static>> {
    use litchi_drawingml::text::{Anchor, Autofit, Direction, Wrap};
    Some(match (key, a) {
        ("valign", Attribute::Anchor(v)) => Value::Token(match v {
            Anchor::Top => "top",
            Anchor::Center => "center",
            Anchor::Bottom => "bottom",
            Anchor::Justified | Anchor::Distributed => return None,
        }),
        ("textDirection", Attribute::Direction(v)) => Value::Token(match v {
            Direction::Horizontal => "horizontal",
            Direction::Vertical => "vertical90",
            Direction::Vertical270 => "vertical270",
            Direction::WordArtVertical => "stacked",
            _ => v.token(),
        }),
        ("wrap", Attribute::Wrap(v)) => Value::Bool(*v == Wrap::Square),
        ("columns", Attribute::Columns(v)) => Value::Int(*v),
        ("margin", Attribute::Insets(sides)) => {
            let mut lengths = Vec::with_capacity(4);
            for side in sides {
                let length = Length::from_emu(side.as_coordinate().rounded_emu().ok()?);
                lengths.push(length.to_string());
            }
            let value = if lengths.iter().all(|v| v == &lengths[0]) {
                lengths.swap_remove(0)
            } else {
                lengths.join(",")
            };
            Value::Text(Cow::Owned(value))
        },
        ("autoFit", Attribute::Autofit(v)) => Value::Token(match v {
            Autofit::None => "none",
            Autofit::Shape => "shape",
            Autofit::Normal => "normal",
        }),
        ("fontScale", Attribute::FontScale(n))
        | ("lnSpcReduction", Attribute::LineReduction(n)) => {
            Value::Text(Cow::Owned(format!("{n}%")))
        },
        ("lineCap", Attribute::LineCap(s)) => Value::Text(Cow::Owned(
            match s.as_str() {
                "rnd" => "round",
                "sq" => "square",
                _ => s,
            }
            .to_owned(),
        )),
        ("startShape", Attribute::StartConnection(id, _))
        | ("endShape", Attribute::EndConnection(id, _)) => Value::Int(i64::from(*id)),
        ("startIdx", Attribute::StartConnection(_, idx))
        | ("endIdx", Attribute::EndConnection(_, idx)) => Value::Int(i64::from(*idx)),
        ("adj", Attribute::Adjustments(guides)) => {
            let mut list = String::new();
            for (name, formula) in guides {
                if !list.is_empty() {
                    list.push(',');
                }
                list.push_str(name);
                list.push(':');
                list.push_str(formula);
            }
            Value::Text(Cow::Owned(list))
        },
        ("lineJoin", Attribute::Join(s)) => Value::Token(s),
        ("miterLimit", Attribute::MiterLimit(v)) => Value::Int(*v),
        ("cmpd", Attribute::Compound(s))
        | ("lineAlign", Attribute::LineAlignment(s))
        | ("lineDash", Attribute::Dash(s))
        | ("headEnd", Attribute::HeadEnd(s))
        | ("tailEnd", Attribute::TailEnd(s))
        | ("compressionState", Attribute::Compression(s)) => Value::Text(Cow::Owned(s.clone())),
        ("opacity", Attribute::Opacity(v))
        | ("brightness", Attribute::Brightness(v))
        | ("contrast", Attribute::Contrast(v)) => return Value::number(*v),
        _ => return None,
    })
}

pub(super) fn cell_merge(xml: &[u8]) -> Result<[Option<i64>; 4]> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let tag = match reader.read_event().map_err(malformed)? {
        Event::Start(tag) | Event::Empty(tag) => tag,
        _ => return Err(malformed("expected a table cell start tag")),
    };
    let span = |key| -> Result<Option<i64>> {
        Ok(attr(&tag, key)?
            .and_then(|v| v.parse::<u32>().ok())
            .filter(|v| *v > 1)
            .map(i64::from))
    };
    let merged = |key| -> Result<Option<i64>> {
        Ok(matches!(attr(&tag, key)?.as_deref(), Some("1" | "true")).then_some(1))
    };
    Ok([
        span(b"gridSpan")?,
        span(b"rowSpan")?,
        merged(b"hMerge")?,
        merged(b"vMerge")?,
    ])
}
