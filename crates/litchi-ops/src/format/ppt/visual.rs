//! Direct OfficeArt and text properties on a slide or shape.
use crate::Result;
use crate::node::Value;
use crate::value::{Color, Length};
use litchi_ppt::odraw::prop::Id;
use litchi_ppt::shapes::ShapeEnum;
use litchi_ppt::{Slide, odraw};
use std::borrow::Cow;

#[path = "geometry.rs"]
mod geometry;

pub(in crate::format::ppt) fn preset(name: &str) -> Option<u16> {
    (1..=23).find(|&kind| geometry::name(kind).eq_ignore_ascii_case(name))
}

#[derive(Default)]
pub(in crate::format::ppt) struct ShapeStyle {
    pub(in crate::format::ppt) rotation: i32,
    direct: Vec<(&'static str, Value<'static>)>,
    fill: Option<String>,
    line: Option<String>,
    width: Option<i32>,
    geometry: Option<u16>,
    flip_h: bool,
    flip_v: bool,
    crop: Option<[f64; 4]>,
}

impl ShapeStyle {
    pub(in crate::format::ppt) fn read(
        slide: &Slide<'_>,
        id: u32,
        reader: &litchi_ppt::Presentation,
    ) -> Result<Self> {
        let Some(drawing) = slide.officeart_drawing()? else {
            return Ok(Self::default());
        };
        let mut pending = drawing.shapes().iter().collect::<Vec<_>>();
        while let Some(shape) = pending.pop() {
            if shape.id() == id {
                let props = shape.props();
                let defaults = reader.drawing_defaults(slide, props).unwrap_or_default();
                let scalar = |id| props.get_int(id).or_else(|| defaults.scalar(id));
                let crops = [
                    Id::BlipCropFromLeft,
                    Id::BlipCropFromTop,
                    Id::BlipCropFromRight,
                    Id::BlipCropFromBottom,
                ]
                .map(scalar);
                return Ok(Self {
                    direct: super::super::styles::read(props, &defaults),
                    rotation: scalar(Id::Rotation).unwrap_or(0),
                    geometry: Some(shape.native_kind().raw()),
                    flip_h: shape.flags().contains(odraw::Flags::FLIP_H),
                    flip_v: shape.flags().contains(odraw::Flags::FLIP_V),
                    width: scalar(Id::LineWidth),
                    fill: color(&defaults, shape, Id::FillColor, Id::Filled),
                    line: color(&defaults, shape, Id::LineColor, Id::AnyLine),
                    crop: crops
                        .iter()
                        .any(Option::is_some)
                        .then(|| crops.map(|v| f64::from(v.unwrap_or(0)) * 100.0 / 65536.0)),
                });
            }
            pending.extend(shape.children());
        }
        Ok(Self::default())
    }

    pub(in crate::format::ppt) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "fill" => self.fill.clone().map(|v| Value::Text(Cow::Owned(v))),
            "line" => self.line.clone().map(|v| Value::Text(Cow::Owned(v))),
            "lineWidth" => self
                .width
                .map(|v| Value::Length(Length::from_emu(i64::from(v)))),
            "flipH" => self.flip_h.then_some(Value::Bool(true)),
            "flipV" => self.flip_v.then_some(Value::Bool(true)),
            "geometry" => self.geometry.map(|v| Value::Text(geometry::name(v))),
            "crop" => Some(Value::Text(Cow::Owned(
                self.crop?
                    .map(|v| crate::format::presentation_values::decimal(v, 3))
                    .join(","),
            ))),
            "cropLeft" => Value::number(self.crop?[0]),
            "cropTop" => Value::number(self.crop?[1]),
            "cropRight" => Value::number(self.crop?[2]),
            "cropBottom" => Value::number(self.crop?[3]),
            "margin" => self
                .direct
                .iter()
                .find(|(key, _)| *key == "padding")
                .and_then(|(_, v)| match v {
                    Value::Length(l) => Some(Value::Text(Cow::Owned(format!("{}emu", l.emu())))),
                    _ => None,
                }),
            _ => self
                .direct
                .iter()
                .find(|(k, _)| *k == key)
                .map(|(_, v)| v.clone()),
        }
    }
}

fn color(
    defaults: &litchi_ppt::slide_order::DrawingDefaults,
    shape: &odraw::Shape<'_>,
    id: Id,
    enabled: Id,
) -> Option<String> {
    let props = shape.props();
    let value = |id| props.get_int(id).or_else(|| defaults.scalar(id));
    let terminal = enabled.raw() | 0x3f;
    let mask = 1 << (terminal - enabled.raw());
    let on = props.get_bool(enabled).or_else(|| {
        defaults
            .scalar(Id::from(terminal))
            .filter(|v| v & (mask << 16) != 0)
            .map(|v| v & mask != 0)
    });
    if on == Some(false) {
        return Some("none".into());
    }
    let paint = if id == Id::FillColor {
        Id::FillType
    } else {
        Id::LineType
    };
    if value(paint).is_some_and(|v| v != 0) {
        return None;
    }
    let [r, g, b] = defaults.rgb(value(id)?)?;
    Some(Color::rgb(r, g, b).to_string())
}

pub(super) fn background(
    slide: &Slide<'_>,
    reader: &litchi_ppt::Presentation,
) -> Result<Option<String>> {
    let Some(drawing) = slide.officeart_drawing()? else {
        return Ok(None);
    };
    for root in drawing.records() {
        if root.kind() != odraw::RecordKind::DgContainer {
            continue;
        }
        let container = odraw::Container::try_new(root.clone()).map_err(litchi_ppt::Error::from)?;
        for record in container
            .find_all(odraw::RecordKind::SpContainer)
            .map_err(litchi_ppt::Error::from)?
        {
            let shape = odraw::Shape::from_record(record, root.limits())
                .map_err(litchi_ppt::Error::from)?;
            if shape.flags().contains(odraw::Flags::BACKGROUND) {
                let defaults = reader
                    .drawing_defaults(slide, shape.props())
                    .unwrap_or_default();
                return Ok(color(&defaults, &shape, Id::FillColor, Id::Filled));
            }
        }
    }
    Ok(None)
}

#[derive(Default)]
pub(in crate::format::ppt) struct ParagraphStyle {
    font: Option<String>,
    east_asian: Option<String>,
    direction: Option<&'static str>,
    spacing: [Option<i16>; 3],
    pub(super) character: crate::format::ppt::elements::CharacterStyle,
    pub(super) list: Option<String>,
    align: Option<&'static str>,
    indent: Option<i32>,
    margin: Option<i16>,
    level: Option<u16>,
}

impl ParagraphStyle {
    pub(in crate::format::ppt) fn read(
        slide: &Slide<'_>,
        shape: Option<&ShapeEnum<'static>>,
        id: u32,
        index: Option<usize>,
        file: &super::Ppt,
        include_defaults: bool,
    ) -> Result<Self> {
        if shape.is_some_and(|s| !super::has_text_body(s)) {
            return Ok(Self::default());
        }
        let body = match file
            .reader()?
            .shared_shape_text_runs(slide.slide_number() - 1, id)
        {
            Ok(Some(body)) => body,
            Ok(None) => return Ok(Self::default()),
            // A bad character run does not invalidate the shape's OfficeArt
            // properties. Only omit the unavailable text style at shape scope.
            Err(litchi_ppt::package::Error::Corrupted(_)) if shape.is_some() && index.is_none() => {
                return Ok(Self::default());
            },
            Err(e) => return Err(e.into()),
        };
        let Some(range) = body.paragraph_range(index) else {
            return Ok(Self::default());
        };
        let offset = range.start;
        let Some(shared) = body.common_style(file.reader()?, slide, range.clone()) else {
            return Ok(Self::default());
        };
        let character = crate::format::ppt::elements::CharacterStyle::common(
            &body,
            range,
            &shared,
            include_defaults,
        );
        let (font, east_asian) = super::super::elements::fonts(file, &shared)?;
        let style = shared.paragraph;
        use litchi_ppt::text_run::ParagraphAlignment as A;
        let (margin, indent) = body.indentation(file.reader()?, slide, index);
        let align = style.alignment.map(|a| match a {
            A::Left => "left",
            A::Center => "center",
            A::Right => "right",
            A::Justify => "justify",
            A::JustifyLow => "justLow",
            A::Distributed => "dist",
            A::ThaiDistributed => "thaiDist",
        });
        let auto = shape
            .and_then(ShapeEnum::as_textbox)
            .and_then(|shape| shape.text_style_extension9())
            .and_then(|ext| {
                let cf = body
                    .runs()
                    .iter()
                    .find(|run| run.start <= offset && offset < run.start + run.length)?;
                let index = cf
                    .format
                    .font_style()
                    .map_or(0, |style| style.pp9_run_group());
                ext.runs
                    .get(usize::from(index))?
                    .paragraph
                    .effective_auto_number_scheme()
            });
        let enabled = style.bullet.map(|b| b.is_some());
        let list = if enabled == Some(false) {
            Some("none".into())
        } else if let Some(scheme) = auto {
            Some(
                match scheme {
                    0 | 8 | 9 => "alphaLc",
                    1 | 10 | 11 => "alphaUc",
                    4..=6 => "romanLc",
                    7 | 14 | 15 => "romanUc",
                    _ => "numbered",
                }
                .to_owned(),
            )
        } else if let Some(c) = style.bullet.flatten() {
            Some(match c {
                '•' | '●' | '○' => "bullet".into(),
                '-' | '–' | '—' => "dash".into(),
                '►' | '▶' | '▸' | '➤' => "arrow".into(),
                '✓' | '✔' => "check".into(),
                '★' | '☆' | '⭐' => "star".into(),
                c => c.to_string(),
            })
        } else {
            enabled.map(|_| "bullet".into())
        };
        Ok(Self {
            character,
            font,
            east_asian,
            direction: style.direction.map(|v| match v {
                litchi_ppt::text_run::ParagraphTextDirection::LeftToRight => "ltr",
                litchi_ppt::text_run::ParagraphTextDirection::RightToLeft => "rtl",
            }),
            spacing: [style.line, style.before, style.after],
            list,
            align,
            indent,
            margin,
            level: style.level,
        })
    }

    pub(in crate::format::ppt) fn value(&self, key: &str) -> Option<Value<'static>> {
        let spacing = |n: i16| {
            Value::Text(Cow::Owned(if n < 0 {
                format!("{}pt", -f64::from(n) / 8.0)
            } else {
                format!("{n}%")
            }))
        };
        match key {
            "direction" => self.direction.map(Value::Token),
            "lineSpacing" => self.spacing[0].map(spacing),
            "spaceBefore" => self.spacing[1].map(spacing),
            "spaceAfter" => self.spacing[2].map(spacing),
            "font" | "font.latin" => self.font.clone().map(|s| Value::Text(Cow::Owned(s))),
            "font.ea" => self.east_asian.clone().map(|s| Value::Text(Cow::Owned(s))),
            "list" => self.list.clone().map(|v| Value::Text(Cow::Owned(v))),
            "align" => self.align.map(Value::Token),
            "indent" => self.indent.map(super::length),
            "marginLeft" => self.margin.map(|v| super::length(i32::from(v))),
            "level" => self.level.map(|v| Value::Int(i64::from(v))),
            _ => self.character.value(key),
        }
    }
}

pub(in crate::format::ppt) fn transition(
    kind: litchi_ppt::transition::TransitionType,
) -> &'static str {
    use litchi_ppt::transition::TransitionType as T;
    match kind {
        T::None => "none",
        T::Blinds => "blinds",
        T::Box => "box",
        T::Checkerboard => "checker",
        T::Cover => "cover",
        T::Cut => "cut",
        T::Dissolve => "dissolve",
        T::Fade => "fade",
        T::RandomBars => "randomBar",
        T::Split => "split",
        T::Strips => "strips",
        T::Uncover => "pull",
        T::Wipe => "wipe",
        T::Push => "push",
        T::Comb => "comb",
        T::Wheel => "wheel",
        T::Wedge => "wedge",
        T::Zoom => "zoom",
        T::Random => "random",
        T::Newsflash => "newsflash",
        T::Diamond => "diamond",
        T::Plus => "plus",
        T::AlphaFade => "alphaFade",
        T::Circle => "circle",
        T::Undefined => "undefined",
        T::Vortex => "vortex",
        T::Shred => "shred",
        T::Switch => "switch",
        T::Flip => "flip",
        T::Gallery => "gallery",
        T::Cube => "cube",
        T::Doors => "doors",
        T::Window => "window",
        T::Ferris => "ferris",
        T::Conveyor => "conveyor",
        T::Rotate => "rotate",
        T::Pan => "pan",
        T::Glitter => "glitter",
        T::Honeycomb => "honeycomb",
        T::Flash => "flash",
        T::Ripple => "ripple",
        T::Fracture => "fracture",
        T::Crush => "crush",
        T::Peel => "peel",
        T::PageCurl => "pageCurl",
        T::Airplane => "airplane",
        T::Origami => "origami",
        T::Morph => "morph",
    }
}
