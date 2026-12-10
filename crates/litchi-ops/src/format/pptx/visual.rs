//! Direct slide and shape properties in the selected PresentationML scene.

use crate::node::Value;
use crate::value::Length;
use crate::{Code, Error, Result};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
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

#[derive(Default)]
pub(super) struct Visual {
    pub(super) fill: Option<String>,
    pub(super) line: Option<String>,
    pub(super) width: Option<i64>,
    pub(super) geometry: Option<String>,
    extra: Vec<(&'static str, Value<'static>)>,
    crop: Option<[Option<f64>; 4]>,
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

impl Visual {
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
                (Some(Part::Root), b"txBody") if pml => Part::TextBody,
                (Some(Part::TextBody), b"bodyPr") if dml => {
                    let props = &mut result.extra;
                    for (name, key) in
                        [(b"anchor".as_slice(), "valign"), (b"vert", "textDirection")]
                    {
                        if let Some(v) = attr(&tag, name)? {
                            let token = match v.as_str() {
                                "t" => "top",
                                "ctr" => "center",
                                "b" => "bottom",
                                "horz" => "horizontal",
                                "vert" => "vertical90",
                                "vert270" => "vertical270",
                                "eaVert" => "eaVert",
                                "wordArtVert" => "stacked",
                                "mongolianVert" => "mongolianVert",
                                "wordArtVertRtl" => "wordArtVertRtl",
                                _ => continue,
                            };
                            props.push((key, Value::Token(token)));
                        }
                    }
                    if let Some(v) = attr(&tag, b"wrap")? {
                        props.push(("wrap", Value::Bool(v == "square")));
                    }
                    if let Some(n) = attr(&tag, b"numCol")?.and_then(|v| v.parse().ok()) {
                        props.push(("columns", Value::Int(n)));
                    }
                    let mut insets = [91_440, 45_720, 91_440, 45_720];
                    let mut stated = false;
                    for (slot, key) in insets.iter_mut().zip([b"lIns", b"tIns", b"rIns", b"bIns"]) {
                        if let Some(v) = attr(&tag, key)? {
                            *slot = Length::parse(&v).map_err(malformed)?.emu();
                            stated = true;
                        }
                    }
                    if stated {
                        let values = insets.map(|n| Length::from_emu(n).to_string());
                        let margin = if insets.iter().all(|n| *n == insets[0]) {
                            values[0].clone()
                        } else {
                            values.join(",")
                        };
                        props.push(("margin", Value::Text(Cow::Owned(margin))));
                    }
                    Part::TextFrame
                },
                (Some(Part::TextFrame), kind @ (b"noAutofit" | b"spAutoFit" | b"normAutofit"))
                    if dml =>
                {
                    let token = match kind {
                        b"noAutofit" => "none",
                        b"spAutoFit" => "shape",
                        _ => "normal",
                    };
                    result.extra.push(("autoFit", Value::Token(token)));
                    for (name, key) in [
                        (b"fontScale".as_slice(), "fontScale"),
                        (b"lnSpcReduction", "lnSpcReduction"),
                    ] {
                        if let Some(v) = attr(&tag, name)? {
                            let pct = match v.strip_suffix('%') {
                                Some(n) => n.parse::<f64>().map_err(malformed)?,
                                None => f64::from(v.parse::<i32>().map_err(malformed)?) / 1000.0,
                            };
                            result
                                .extra
                                .push((key, Value::Text(Cow::Owned(format!("{pct}%")))));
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
                    result.fill = Some("none".into());
                    Part::Other
                },
                (Some(Part::Line), b"noFill") if dml => {
                    result.line = Some("none".into());
                    Part::Other
                },
                (Some(Part::ShapeProps), b"ln") if dml => {
                    for (attr_key, prop) in [
                        (b"cap".as_slice(), "lineCap"),
                        (b"cmpd", "cmpd"),
                        (b"algn", "lineAlign"),
                    ] {
                        if let Some(value) = attr(&tag, attr_key)? {
                            let value = match value.as_str() {
                                "rnd" => "round",
                                "sq" => "square",
                                _ => &value,
                            };
                            result
                                .extra
                                .push((prop, Value::Text(Cow::Owned(value.to_owned()))));
                        }
                    }
                    result.width = attr(&tag, b"w")?
                        .and_then(|value| value.parse::<i64>().ok())
                        .filter(|width| (0..=20_116_800).contains(width));
                    Part::Line
                },
                (Some(Part::Line), join @ (b"round" | b"bevel" | b"miter")) if dml => {
                    result.extra.push((
                        "lineJoin",
                        Value::Token(match join {
                            b"miter" => "miter",
                            b"bevel" => "bevel",
                            _ => "round",
                        }),
                    ));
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
                        result.extra.push(("miterLimit", Value::Int(n)));
                    }
                    Part::Other
                },
                (Some(Part::Line), n @ (b"headEnd" | b"tailEnd" | b"prstDash")) if dml => {
                    let (key, prop) = match n {
                        b"headEnd" => (b"type".as_slice(), "headEnd"),
                        b"tailEnd" => (b"type".as_slice(), "tailEnd"),
                        _ => (b"val".as_slice(), "lineDash"),
                    };
                    if let Some(value) = attr(&tag, key)? {
                        result.extra.push((prop, Value::Text(Cow::Owned(value))));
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
                    if let Some(s) = attr(&tag, b"cstate")? {
                        result
                            .extra
                            .push(("compressionState", Value::Text(Cow::Owned(s))));
                    }
                    Part::Blip
                },
                (Some(Part::Blip), local @ (b"alphaModFix" | b"lum")) if dml => {
                    for (key, prop) in [
                        (b"amt".as_slice(), "opacity"),
                        (b"bright", "brightness"),
                        (b"contrast", "contrast"),
                    ] {
                        if (local == b"alphaModFix") != (key == b"amt") {
                            continue;
                        }
                        if let Some(s) = attr(&tag, key)? {
                            let pct = if let Some(p) = s.strip_suffix('%') {
                                p.parse::<f64>().ok()
                            } else {
                                s.parse::<i32>().ok().map(|n| f64::from(n) / 1000.0)
                            };
                            if let Some(v) = pct.and_then(|n| {
                                Value::number(if key == b"amt" { n / 100.0 } else { n })
                            }) {
                                result.extra.push((prop, v));
                            }
                        }
                    }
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
            "geometry" => self.geometry.clone().map(|s| Value::Text(Cow::Owned(s))),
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
            _ => self
                .extra
                .iter()
                .find(|(name, _)| *name == key)
                .map(|(_, value)| value.clone()),
        }
    }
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
