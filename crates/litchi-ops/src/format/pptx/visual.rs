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
    pub(super) transition: Option<String>,
    crop: Option<[f64; 4]>,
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
    Transition,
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
                (Some(Part::Root), b"spPr") if pml => Part::ShapeProps,
                (Some(Part::Root), b"blipFill") if pml => Part::PictureFill,
                (Some(Part::Root), b"cSld") if pml => Part::SlideData,
                (Some(Part::SlideData), b"bg") if pml => Part::Background,
                (Some(Part::Background), b"bgPr") if pml => Part::BackgroundProps,
                (Some(Part::Root), b"transition") if pml => Part::Transition,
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
                        .map(|v| v.parse())
                        .transpose()
                        .map_err(malformed)?;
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
                    let mut edges = [0.0; 4];
                    for (edge, key) in edges.iter_mut().zip([b"l", b"t", b"r", b"b"]) {
                        if let Some(value) = attr(&tag, key)? {
                            *edge = if let Some(percent) = value.strip_suffix('%') {
                                percent.parse::<f64>().map_err(malformed)?
                            } else {
                                f64::from(value.parse::<i32>().map_err(malformed)?) / 1000.0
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
                    let color = litchi_drawingml::color::read(fragment, &Default::default())
                        .map_err(malformed)?;
                    let text = super::super::text::drawing_color(&color).map(|c| c.to_string());
                    if owner == Part::Fill {
                        result.fill = text;
                    } else {
                        result.line = text;
                    }
                    continue;
                },
                (Some(Part::Transition), name) if pml && !matches!(name, b"sndAc" | b"extLst") => {
                    result.transition =
                        Some(std::str::from_utf8(name).map_err(malformed)?.to_owned());
                    Part::Other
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
            "transition" => self.transition.clone().map(|s| Value::Text(Cow::Owned(s))),
            "crop" => Some(Value::Text(Cow::Owned(
                self.crop?
                    .map(|v| super::super::text::decimal(v, 3))
                    .join(","),
            ))),
            "cropLeft" => Value::number(self.crop?[0]),
            "cropTop" => Value::number(self.crop?[1]),
            "cropRight" => Value::number(self.crop?[2]),
            "cropBottom" => Value::number(self.crop?[3]),
            _ => None,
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
            .map(|v| v.parse::<u32>())
            .transpose()
            .map_err(malformed)?
            .filter(|v| *v > 1)
            .map(i64::from))
    };
    let merged = |key| -> Result<Option<i64>> {
        match attr(&tag, key)?.as_deref() {
            Some("1" | "true") => Ok(Some(1)),
            None | Some("0" | "false") => Ok(None),
            Some(_) => Err(malformed("invalid table cell merge flag")),
        }
    };
    Ok([
        span(b"gridSpan")?,
        span(b"rowSpan")?,
        merged(b"hMerge")?,
        merged(b"vMerge")?,
    ])
}
