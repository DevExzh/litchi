//! Direct slide and shape properties in the selected PresentationML scene.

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

use litchi_pptx::shape::appearance::{Appearance, Attribute, Paint};

#[derive(Default)]
pub(super) struct Visual(Appearance);

fn paint(fill: Option<&Paint>) -> Option<Cow<'static, str>> {
    match fill? {
        Paint::None => Some(Cow::Borrowed("none")),
        Paint::Solid(color) => {
            super::super::text::drawing_color(color).map(|c| Cow::Owned(c.to_string()))
        },
        _ => None,
    }
}

pub(super) fn background(scene: &litchi_pptx::shape::owned::Scene) -> Result<Option<String>> {
    let appearance = Appearance::of_scene(scene)?;
    Ok(paint(appearance.fill.as_ref()).map(Cow::into_owned))
}

impl Visual {
    pub(super) fn of_shape(shape: litchi_pptx::shape::Shape<'_>) -> Result<Self> {
        Ok(Self(Appearance::of_shape(shape)?))
    }
    pub(super) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "fill" | "background" => paint(self.0.fill.as_ref()).map(Value::Text),
            "line" => paint(self.0.line.as_ref()).map(Value::Text),
            "geometry" => self.0.geometry.clone().map(|s| Value::Text(Cow::Owned(s))),
            "lineWidth" => self
                .0
                .line_width
                .map(|v| Value::Length(Length::from_emu(v))),
            "crop" => {
                let [left, top, right, bottom] = self.0.crop?;
                let crop =
                    [left?, top?, right?, bottom?].map(|v| super::super::text::decimal(v, 3));
                Some(Value::Text(Cow::Owned(crop.join(","))))
            },
            "cropLeft" => Value::number(self.0.crop?[0]?),
            "cropTop" => Value::number(self.0.crop?[1]?),
            "cropRight" => Value::number(self.0.crop?[2]?),
            "cropBottom" => Value::number(self.0.crop?[3]?),
            _ => self
                .0
                .attributes
                .iter()
                .find_map(|attr| attribute(key, attr)),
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
                let length = match side.as_emu() {
                    Some(emu) => Length::from_emu(i64::from(emu)),
                    None => Length::parse(&side.to_string()).ok()?,
                };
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
