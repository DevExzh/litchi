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
    pub(in crate::format::ppt) fn read(slide: &Slide<'_>, id: u32) -> Result<Self> {
        let Some(drawing) = slide.officeart_drawing()? else {
            return Ok(Self::default());
        };
        let mut pending = drawing.shapes().iter().collect::<Vec<_>>();
        while let Some(shape) = pending.pop() {
            if shape.id() == id {
                let props = shape.props();
                let crops = [
                    Id::BlipCropFromLeft,
                    Id::BlipCropFromTop,
                    Id::BlipCropFromRight,
                    Id::BlipCropFromBottom,
                ]
                .map(|id| props.get_int(id));
                return Ok(Self {
                    direct: super::super::styles::read(props),
                    rotation: props.get_int(Id::Rotation).unwrap_or(0),
                    geometry: Some(shape.native_kind().raw()),
                    flip_h: shape.flags().contains(odraw::Flags::FLIP_H),
                    flip_v: shape.flags().contains(odraw::Flags::FLIP_V),
                    width: props.get_int(Id::LineWidth),
                    fill: color(slide, shape, Id::FillColor, Id::Filled)?,
                    line: color(slide, shape, Id::LineColor, Id::AnyLine)?,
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
    slide: &Slide<'_>,
    shape: &odraw::Shape<'_>,
    id: Id,
    enabled: Id,
) -> Result<Option<String>> {
    if shape.props().get_bool(enabled) == Some(false) {
        return Ok(Some("none".into()));
    }
    if id == Id::FillColor
        && shape
            .props()
            .get_int(Id::FillType)
            .is_some_and(|kind| kind != 0)
    {
        return Ok(None);
    }
    let Some(c) = shape.props().get_color(id) else {
        return Ok(None);
    };
    let rgb = if let Some(rgb) = c.rgb() {
        rgb
    } else if c.flags() == 8 {
        let Some(atom) = slide
            .record()
            .children
            .iter()
            .find(|r| r.record_type_raw == 0x07f0 && r.instance == 1)
        else {
            return Ok(None);
        };
        let s = litchi_ppt::ColorSchemeAtom::parse(atom)?.scheme;
        let palette = [
            s.background,
            s.text_and_lines,
            s.shadows,
            s.title_text,
            s.fills,
            s.accent,
            s.accent_and_hyperlink,
            s.accent_and_followed_hyperlink,
        ];
        let Some(rgb) = palette.get((c.raw() & 255) as usize) else {
            return Ok(None);
        };
        (rgb.red, rgb.green, rgb.blue)
    } else {
        return Ok(None);
    };
    Ok(Some(Color::rgb(rgb.0, rgb.1, rgb.2).to_string()))
}

pub(super) fn background(slide: &Slide<'_>) -> Result<Option<String>> {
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
                return color(slide, &shape, Id::FillColor, Id::Filled);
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
        index: usize,
        file: &super::Ppt,
    ) -> Result<Self> {
        if shape.is_some_and(|s| !super::has_text_body(s)) {
            return Ok(Self::default());
        }
        let Some(body) = slide.shape_text_runs(id)? else {
            return Ok(Self::default());
        };
        let offset = body
            .text()
            .split('\r')
            .take(index)
            .map(|s| s.encode_utf16().count() + 1)
            .sum();
        let run = body
            .runs()
            .iter()
            .find(|r| r.start <= offset && offset < r.start + r.length);
        let character = run
            .map(|r| crate::format::ppt::elements::CharacterStyle::read(&r.format))
            .unwrap_or_default();
        let (font, east_asian) = if let Some(r) = run {
            super::super::elements::fonts(file, &r.format)?
        } else {
            (None, None)
        };
        let Some((level, pf)) = body.paragraph_style_at(offset) else {
            return Ok(Self {
                character,
                font,
                east_asian,
                ..Self::default()
            });
        };
        use litchi_ppt::text_run::ParagraphAlignment as A;
        let align = pf.text_alignment().map(|a| match a {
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
        let enabled = pf
            .bullet_flags()
            .filter(|_| pf.masks() & 1 != 0)
            .map(|f| f.has_bullet());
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
        } else if let Some(c) = pf.bullet_char().and_then(|c| char::from_u32(u32::from(c))) {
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
            direction: pf.text_direction().map(|v| match v {
                litchi_ppt::text_run::ParagraphTextDirection::LeftToRight => "ltr",
                litchi_ppt::text_run::ParagraphTextDirection::RightToLeft => "rtl",
            }),
            spacing: [pf.line_spacing(), pf.space_before(), pf.space_after()],
            list,
            align,
            indent: pf
                .indent()
                .zip(pf.left_margin())
                .map(|(first, margin)| i32::from(first) - i32::from(margin)),
            margin: pf.left_margin(),
            level: Some(level),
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
