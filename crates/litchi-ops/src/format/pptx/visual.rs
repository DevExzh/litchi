//! Direct slide and shape properties in the selected PresentationML scene.

use super::super::spec::{SHAPE_READ_PROPS, ShapeKey};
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

// Both direct property lookup and complete format iteration read these
// keys from the same local DrawingML properties.
macro_rules! drawing_keys {
    () => {
        ShapeKey::LineDash
            | ShapeKey::LineCap
            | ShapeKey::LineJoin
            | ShapeKey::MiterLimit
            | ShapeKey::Compound
            | ShapeKey::LineAlign
            | ShapeKey::HeadEnd
            | ShapeKey::TailEnd
            | ShapeKey::Opacity
            | ShapeKey::LineOpacity
            | ShapeKey::Gradient
            | ShapeKey::LineGradient
            | ShapeKey::Pattern
            | ShapeKey::Shadow
            | ShapeKey::InnerShadow
            | ShapeKey::Glow
            | ShapeKey::SoftEdge
            | ShapeKey::Reflection
            | ShapeKey::Fill
            | ShapeKey::Line
            | ShapeKey::LineWidth
            | ShapeKey::Geometry
            | ShapeKey::Adjustments
            | ShapeKey::BodyAnchor
            | ShapeKey::BodyDirection
            | ShapeKey::Wrap
            | ShapeKey::Columns
            | ShapeKey::Insets
            | ShapeKey::AutoFit
            | ShapeKey::FontScale
            | ShapeKey::LineReduction
    };
}
pub(super) use drawing_keys;

#[derive(Default)]
pub(super) struct Visual {
    pub(super) fill: Option<String>,
    pub(super) line: Option<String>,
    pub(super) width: Option<i64>,
    pub(super) geometry: Option<String>,
    crop: Option<[Option<f64>; 4]>,
    attributes: Vec<Attribute>,
    background: super::super::background::Background,
    style: Option<Box<litchi_pptx::opened::ShapeStyle>>,
    omitted_paint: bool,
}

#[derive(Clone, Copy, PartialEq)]
enum Part {
    Root,
    SlideData,
    Background,
    BackgroundProps,
    Image,
    Blip,
    ShapeProps,
    Line,
    Fill,
    LineFill,
    PictureFill,
    Effects,
    Gradient,
    Other,
}

pub(super) fn background(
    scene: &litchi_pptx::shape::owned::Scene,
) -> Result<super::super::background::Background> {
    let mut visual = Visual::read(litchi_pptx::shape::owned::raw::xml(scene))?;
    visual.background.paint = visual.fill;
    Ok(visual.background)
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
                (Some(Part::Root), b"spPr") if pml => Part::ShapeProps,
                (Some(Part::ShapeProps), b"effectLst") if dml => Part::Effects,
                (Some(Part::ShapeProps | Part::Line), b"gradFill" | b"pattFill")
                | (Some(Part::Effects), _)
                    if dml =>
                {
                    result.omitted_paint |= read_style(
                        result.style.get_or_insert_default(),
                        stack.last() == Some(&Part::Line),
                        &tag,
                        &reader,
                        open,
                        None,
                    )
                    .is_none();
                    // The wire keys describe colors, stops and angle. A new
                    // shape has no explicit rotation or shadow alignment.
                    if local.as_ref() == b"gradFill" {
                        result.omitted_paint |= attr(&tag, b"rotWithShape")?.is_some();
                        Part::Gradient
                    } else {
                        if local.as_ref() == b"outerShdw" {
                            result.omitted_paint |= attr(&tag, b"algn")?.is_some();
                        }
                        Part::Other
                    }
                },
                (Some(Part::Gradient), b"lin") if dml => {
                    result.omitted_paint |=
                        attr(&tag, b"scaled")?.as_deref().and_then(lexical::boolean) != Some(true);
                    Part::Other
                },
                (Some(Part::ShapeProps), b"effectDag" | b"grpFill" | b"blipFill") if dml => {
                    result.omitted_paint = true;
                    Part::Other
                },
                (Some(Part::Root), b"blipFill") if pml => Part::PictureFill,
                (Some(Part::Root), b"cSld") if pml => Part::SlideData,
                (Some(Part::SlideData), b"bg") if pml => {
                    result.background.direct = true;
                    Part::Background
                },
                (Some(Part::Background), b"bgPr") if pml => Part::BackgroundProps,
                (Some(Part::BackgroundProps), b"blipFill") if dml => {
                    result.fill = Some("image".into());
                    Part::Image
                },
                (Some(Part::Image), b"blip") if dml => Part::Blip,
                (Some(Part::Image), b"stretch") if dml => {
                    result.background.mode = Some("stretch");
                    Part::Other
                },
                (Some(Part::Image), b"tile") if dml => {
                    let scale = |key: &[u8]| {
                        attr(&tag, key)
                            .ok()
                            .flatten()
                            .map_or(Some(100.), |s| lexical::percent_value_in(&s, 1000, 500_000))
                    };
                    result.background.mode = Some("tile");
                    if let Some(x) = scale(b"sx")
                        && Some(x) == scale(b"sy")
                    {
                        result.background.scale = Some(x.round() as i64);
                    }
                    Part::Other
                },
                (Some(Part::Blip), b"alphaModFix") if dml => {
                    result.background.alpha = attr(&tag, b"amt")?
                        .and_then(|s| lexical::percent_value_in(&s, 0, 100_000))
                        .map(|n| n.round() as i64);
                    Part::Other
                },
                (Some(Part::BackgroundProps), b"gradFill") if dml => {
                    let mut style = litchi_pptx::opened::ShapeStyle::default();
                    let mut scaled = true;
                    result.fill =
                        read_style(&mut style, false, &tag, &reader, open, Some(&mut scaled))
                            .filter(|()| style.opacity.is_none())
                            .and_then(|()| super::super::style::value(&style, ShapeKey::Gradient))
                            .map(|v| {
                                if scaled {
                                    v.to_string()
                                } else {
                                    format!("{v};scaled=0")
                                }
                            });
                    Part::Other
                },
                (Some(Part::ShapeProps | Part::BackgroundProps), b"solidFill") if dml => Part::Fill,
                (Some(Part::Line), b"solidFill") if dml => Part::LineFill,
                (Some(Part::BackgroundProps), b"noFill") if dml => {
                    result.fill = Some("noFill".into());
                    Part::Other
                },
                (Some(Part::ShapeProps), b"noFill") if dml => {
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
                            let text = super::super::text::drawing_color(&color)
                                .map(|color| color.to_string());
                            if text.is_some()
                                && let Some(alpha) = alpha(&color)
                            {
                                if stack.contains(&Part::BackgroundProps) {
                                    result.background.alpha = Some((i64::from(alpha) + 500) / 1000);
                                }
                                let style = result.style.get_or_insert_default();
                                if owner == Part::LineFill {
                                    style.line_opacity = Some(Some(alpha));
                                } else {
                                    style.opacity = Some(Some(alpha));
                                }
                            }
                            text
                        },
                        Err(litchi_drawingml::Error::Invalid(_)) => None,
                        Err(error) => return Err(litchi_pptx::Error::from(error).into()),
                    };
                    result.omitted_paint |= text.is_none();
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

    // Only the dump iterator's own snapshot is adjusted. The public shape
    // view retains the producer's colors, including explicit alpha bytes.
    pub(super) fn prepare_dump(&mut self, placeholder: bool) -> bool {
        // Placeholder text is restored with a single replacement. It
        // cannot be combined with drawing edits.
        if placeholder && self.style.take().is_some() {
            self.omitted_paint = true;
        }
        for (line, paint) in [(false, &mut self.fill), (true, &mut self.line)] {
            let colored = if let Some(text) = paint {
                if text.starts_with('#')
                    && matches!(text.len(), 7 | 9)
                    && text[1..].bytes().all(|c| c.is_ascii_hexdigit())
                {
                    // The opaque base and the exact alpha are separate
                    // assignments, so the replay avoids 8-bit rounding.
                    text.truncate(7);
                    true
                } else {
                    if text != "none" {
                        *paint = None;
                        self.omitted_paint = true;
                    }
                    false
                }
            } else {
                false
            };
            if !colored && let Some(style) = &mut self.style {
                if line && style.line_gradient.is_none() {
                    self.omitted_paint |= style.line_opacity.take().is_some();
                } else if !line && style.gradient.is_none() && style.pattern.is_none() {
                    self.omitted_paint |= style.opacity.take().is_some();
                }
            }
        }
        self.omitted_paint
    }

    pub(super) fn shape_value(&self, key: ShapeKey) -> Option<Value<'static>> {
        if key as usize >= ShapeKey::Opacity as usize {
            super::super::style::value(self.style.as_deref()?, key)
        } else {
            self.value(SHAPE_READ_PROPS[key as usize].name)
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

use litchi_drawingml::{
    chart::edit::formatting::{Color, Fill},
    color as drawing, fill, lexical,
};

fn alpha(c: &drawing::Value) -> Option<u32> {
    c.as_transformed()?
        .transforms()
        .iter()
        .find_map(|t| match t {
            drawing::Transform::Alpha(a) => Some(a.value()),
            _ => None,
        })
}

// The compound paint keys can carry only one shared alpha. Never flatten
// other transforms into an unmodified theme slot or RGB color.
fn paint(c: &drawing::Value) -> Option<(Color, Option<u32>)> {
    use drawing::{Base, Value as C};
    let a = alpha(c);
    if let Some(t) = c.as_transformed()
        && t.transforms().len() != usize::from(a.is_some())
    {
        return None;
    }
    let system = match c {
        C::System(s) => Some(s),
        C::Transformed(t) => match t.base() {
            Base::System(s) => Some(s),
            _ => None,
        },
        _ => None,
    };
    let base = if let Some(s) = system {
        Color::Rgb(s.last_rgb()?)
    } else {
        match super::super::text::drawing_color(c)?.base() {
            crate::value::Base::Rgb(rgb) => {
                Color::Rgb(drawing::Rgb::new(rgb.red(), rgb.green(), rgb.blue()))
            },
            crate::value::Base::Scheme(v) => {
                Color::Scheme(drawing::Scheme::from_token(v.drawing_token())?)
            },
            _ => return None,
        }
    };
    Some((base, a))
}

fn read_style(
    style: &mut litchi_pptx::opened::ShapeStyle,
    line: bool,
    tag: &BytesStart<'_>,
    reader: &NsReader<&[u8]>,
    open: bool,
    scaling: Option<&mut bool>,
) -> Option<()> {
    let mut r = reader.clone();
    r.config_mut().expand_empty_elements = true;
    let get = |k: &[u8]| attr(tag, k).ok().flatten();
    let num = |k: &[u8]| get(k).as_deref().unwrap_or("0").parse::<u32>().ok();
    match tag.local_name().as_ref() {
        b"gradFill" if open => {
            fill::only_attributes(tag, &[b"rotWithShape"])?;
            if let Some(rotation) = get(b"rotWithShape") {
                lexical::boolean(&rotation)?;
            }
            let mut stops = Vec::new();
            let (Fill::Linear(colors, angle), scaled) =
                Fill::read_linear_with_scale(&mut r, Some((&mut stops, paint)))?
            else {
                return None;
            };
            if let Some(flag) = scaling {
                *flag = scaled;
            }
            let a = stops.first()?.1;
            if stops.iter().any(|(_, n)| *n != a) {
                return None;
            }
            let uniform = stops
                .iter()
                .enumerate()
                .all(|(i, (p, _))| *p as usize == i * 100_000 / (stops.len() - 1));
            let positions = if uniform {
                Vec::new()
            } else {
                stops.into_iter().map(|(n, _)| n).collect()
            };
            let gradient = Some(Some((colors, positions, angle)));
            if line {
                style.line_gradient = gradient;
                style.line_opacity = a.map(Some);
            } else {
                style.gradient = gradient;
                style.opacity = a.map(Some);
            }
        },
        b"pattFill" if !line && open => {
            fill::only_attributes(tag, &[b"prst"])?;
            let kind = litchi_pptx::backgrounds::PatternType::from_token(&get(b"prst")?)?;
            let mut read = |k: &[u8]| {
                fill::child(&mut r, k)??;
                paint(&fill::read_color(&mut r)?)
            };
            let (fg, a) = read(b"fgClr")?;
            let (bg, b) = read(b"bgClr")?;
            fill::end(&mut r)?;
            if a != b {
                return None;
            }
            style.pattern = Some(Some((kind, fg, bg)));
            style.opacity = a.map(Some);
        },
        b"softEdge" => {
            fill::only_attributes(tag, &[b"rad"])?;
            if open {
                fill::end(&mut r)?;
            }
            style.soft_edge = Some(Some(get(b"rad")?.parse().ok()?));
        },
        b"reflection" => {
            fill::only_attributes(
                tag,
                &[
                    b"blurRad",
                    b"stA",
                    b"endPos",
                    b"dist",
                    b"dir",
                    b"sy",
                    b"algn",
                    b"rotWithShape",
                ],
            )?;
            if open {
                fill::end(&mut r)?;
            }
            let percent = |k: &[u8]| lexical::percentage(&get(k)?).ok();
            let end = percent(b"endPos")?;
            if !matches!(end, 50_000 | 75_000 | 100_000)
                || num(b"blurRad")? != 6350
                || num(b"dir")? != 5_400_000
                || num(b"dist")? != 0
                || percent(b"stA")? != 50_000
                || percent(b"sy")? != -100_000
                || get(b"algn")? != "bl"
                || lexical::boolean(&get(b"rotWithShape")?)?
            {
                return None;
            }
            style.reflection = Some(Some(end as u32));
        },
        kind @ (b"glow" | b"innerShdw" | b"outerShdw") if open => {
            let (c, a) = paint(&fill::read_color(&mut r)?)?;
            let a = a.unwrap_or(100_000);
            if kind == b"glow" {
                fill::only_attributes(tag, &[b"rad"])?;
                style.glow = Some(Some((c, num(b"rad")?, a)));
            } else {
                if kind == b"outerShdw" {
                    fill::only_attributes(
                        tag,
                        &[
                            b"blurRad",
                            b"dist",
                            b"dir",
                            b"rotWithShape",
                            b"algn",
                            b"sx",
                            b"sy",
                            b"kx",
                            b"ky",
                        ],
                    )?;
                    if let Some(a) = get(b"algn")
                        && !matches!(
                            a.as_str(),
                            "tl" | "t" | "tr" | "l" | "ctr" | "r" | "bl" | "b" | "br"
                        )
                    {
                        return None;
                    }
                    for key in [b"sx", b"sy"] {
                        if let Some(value) = get(key)
                            && lexical::percentage(&value).ok()? != 100_000
                        {
                            return None;
                        }
                    }
                    for key in [b"kx", b"ky"] {
                        if let Some(value) = get(key)
                            && value.parse::<i32>().ok()? != 0
                        {
                            return None;
                        }
                    }
                } else {
                    fill::only_attributes(tag, &[b"blurRad", b"dist", b"dir", b"rotWithShape"])?;
                }
                let angle = num(b"dir")?;
                if angle >= 21_600_000 {
                    return None;
                }
                let v = Some(Some((c, num(b"blurRad")?, num(b"dist")?, angle, a)));
                if kind == b"innerShdw" {
                    style.inner_shadow = v;
                } else {
                    if lexical::boolean(&get(b"rotWithShape")?)? {
                        return None;
                    }
                    style.shadow = v;
                }
            }
        },
        _ => return None,
    }
    Some(())
}
