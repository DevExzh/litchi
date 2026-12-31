//! Direct OfficeArt and text properties on a slide or shape.
use crate::Result;
use crate::node::Value;
use crate::value::{Color, Length};
use litchi_ppt::odraw::prop::Id;
use litchi_ppt::shapes::ShapeEnum;
use litchi_ppt::{Slide, odraw};
use std::borrow::Cow;
use std::collections::HashMap;
use std::sync::Mutex;

#[path = "geometry.rs"]
mod geometry;

pub(in crate::format::ppt) fn preset(name: &str) -> Option<u16> {
    (1..=23).find(|&kind| geometry::name(kind).eq_ignore_ascii_case(name))
}

// Each style can own dozens of properties. Keep at most a quarter of
// an OfficeArt ID cluster in the index, even on a densely populated slide.
const STYLE_GROUP_SIZE: u32 = 256;

/// Only build an index when a second lookup reaches the same slide.
/// The entries belong to this immutable presentation and are replaced
/// on the next slide. A single-shape lookup still resolves just its style.
#[derive(Default)]
pub(in crate::format::ppt) struct SlideStyles(Mutex<Option<StyleIndex>>);

struct StyleIndex {
    number: usize,
    group: u32,
    styles: Option<HashMap<u32, ShapeStyle>>,
}

impl SlideStyles {
    pub(in crate::format::ppt) fn read(
        &self,
        slide: &Slide<'_>,
        id: u32,
        reader: &litchi_ppt::Presentation,
    ) -> Result<ShapeStyle> {
        let number = slide.slide_number();
        let group = id / STYLE_GROUP_SIZE;
        {
            let mut cache = self
                .0
                .lock()
                .unwrap_or_else(std::sync::PoisonError::into_inner);
            if let Some(index) = cache.as_mut().filter(|index| index.number == number) {
                if index.group == group
                    && let Some(styles) = &index.styles
                {
                    return Ok(styles.get(&id).cloned().unwrap_or_default());
                }
                // Release the old property vectors before allocating the next group.
                index.styles = None;
            } else {
                *cache = Some(StyleIndex {
                    number,
                    group,
                    styles: None,
                });
                drop(cache);
                return ShapeStyle::read(slide, id, reader);
            }
        }
        let Some(drawing) = slide.officeart_drawing()? else {
            return Ok(ShapeStyle::default());
        };
        let mut styles = HashMap::new();
        let mut masters = HashMap::new();
        let mut pictures = litchi_ppt::presentation::FillPictures::new(reader);
        let mut pending = drawing.shapes().iter().collect::<Vec<_>>();
        while let Some(shape) = pending.pop() {
            pending.extend(shape.children());
            if shape.id() / STYLE_GROUP_SIZE != group {
                continue;
            }
            // Keep the first match in the same reverse depth-first walk as
            // ShapeStyle::read, including duplicate IDs in nested groups.
            styles.entry(shape.id()).or_insert_with(|| {
                let props = shape.props();
                let key = props.get_int(Id::ShapeMaster);
                let defaults = masters
                    .entry(key)
                    .or_insert_with(|| reader.drawing_defaults(slide, props).unwrap_or_default());
                ShapeStyle::from_shape(shape, defaults, &mut pictures)
            });
        }
        let style = styles.get(&id).cloned().unwrap_or_default();
        if let Ok(mut cache) = self.0.lock() {
            *cache = Some(StyleIndex {
                number,
                group,
                styles: Some(styles),
            });
        }
        Ok(style)
    }
}

#[derive(Clone)]
enum ShapeFill {
    Paint(String),
    Pattern([u8; 8], [[u8; 3]; 2]),
    Image,
}

#[derive(Clone, Default)]
pub(in crate::format::ppt) struct ShapeStyle {
    pub(in crate::format::ppt) rotation: i32,
    direct: Vec<(&'static str, Value<'static>)>,
    pub(in crate::format::ppt) stale_shade: bool,
    fill: Option<ShapeFill>,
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
                return Ok(Self::from_shape(
                    shape,
                    &defaults,
                    &mut litchi_ppt::presentation::FillPictures::new(reader),
                ));
            }
            pending.extend(shape.children());
        }
        Ok(Self::default())
    }

    fn from_shape(
        shape: &odraw::Shape<'_>,
        defaults: &litchi_ppt::slide_order::DrawingDefaults,
        pictures: &mut litchi_ppt::presentation::FillPictures<'_>,
    ) -> Self {
        let props = shape.props();
        let scalar = |id| props.get_int(id).or_else(|| defaults.scalar(id));
        let crops = [
            Id::BlipCropFromLeft,
            Id::BlipCropFromTop,
            Id::BlipCropFromRight,
            Id::BlipCropFromBottom,
        ]
        .map(scalar);
        Self {
            direct: super::super::styles::read(props, defaults),
            stale_shade: defaults.stale_shade_colors(props),
            fill: match scalar(Id::FillType) {
                Some(2 | 3) if defaults.filled(props) => Some(ShapeFill::Image),
                Some(1) if defaults.filled(props) => {
                    match litchi_ppt::slide_order::DrawingChange::read_bitmap(
                        props, defaults, pictures,
                    ) {
                        Some(litchi_ppt::slide_order::DrawingChange::Pattern(mask, colors)) => {
                            Some(ShapeFill::Pattern(mask, colors))
                        },
                        _ => None,
                    }
                },
                _ => color(defaults, shape, Id::FillColor, Id::Filled).map(ShapeFill::Paint),
            },
            rotation: scalar(Id::Rotation).unwrap_or(0),
            geometry: Some(
                if shape.native_kind().raw() == 20
                    && shape.flags().contains(odraw::Flags::CONNECTOR)
                {
                    32
                } else {
                    shape.native_kind().raw()
                },
            ),
            flip_h: shape.flags().contains(odraw::Flags::FLIP_H),
            flip_v: shape.flags().contains(odraw::Flags::FLIP_V),
            width: scalar(Id::LineWidth),
            line: color(defaults, shape, Id::LineColor, Id::AnyLine),
            crop: crops
                .iter()
                .any(Option::is_some)
                .then(|| crops.map(|v| f64::from(v.unwrap_or(0)) * 100.0 / 65536.0)),
        }
    }

    /// PowerPoint stretches the stored rectangle before undoing its
    /// quadrant swap. Keep the mapped centre and exchange the scale
    /// factors used for a turned member's logical width and height.
    pub(super) fn place_member(
        &mut self,
        space: crate::format::group_space::GroupSpace,
        bounds: Option<(i32, i32, i32, i32)>,
    ) {
        if !litchi_ppt::Anchor::is_transposed(self.rotation) {
            return;
        }
        let Some((x, y, w, h)) = bounds else {
            return;
        };
        let [x, y, mw, mh] = space.map_box([x, y, w, h].map(i64::from));
        let [_, _, height, width] = space.map_box([0, 0, h, w].map(i64::from));
        for (key, v) in [
            ("x", x + (mw - width) / 2.),
            ("y", y + (mh - height) / 2.),
            ("width", width),
            ("height", height),
        ] {
            self.direct.push((
                key,
                Value::Length(Length::from_emu(crate::format::group_space::round(
                    v * 1587.5,
                ))),
            ));
        }
    }

    pub(super) fn connections(&mut self, slide: &Slide<'_>, id: u32) {
        let Ok(Some(rule)) = slide.connector_rule(id) else {
            return;
        };
        for (shape, site, target, index) in [
            (
                "startShape",
                "startIdx",
                rule.start_shape_id(),
                rule.start_connection_site(),
            ),
            (
                "endShape",
                "endIdx",
                rule.end_shape_id(),
                rule.end_connection_site(),
            ),
        ] {
            if !matches!(target, 0 | u32::MAX) {
                self.direct.push((shape, Value::Int(i64::from(target))));
                self.direct.push((site, Value::Int(i64::from(index))));
            }
        }
    }

    pub(in crate::format::ppt) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "pattern" | "fill" => match self.fill.as_ref()? {
                ShapeFill::Image if key == "fill" => Some(Value::Text(Cow::Borrowed("image"))),
                ShapeFill::Paint(text) if key == "fill" => {
                    Some(Value::Text(Cow::Owned(text.clone())))
                },
                ShapeFill::Pattern(mask, colors) if key == "pattern" => Some(Value::Text(
                    Cow::Owned(super::super::styles::bitmap::format(*mask, *colors)),
                )),
                _ => None,
            },
            "line" => self.line.clone().map(|v| Value::Text(Cow::Owned(v))),
            "lineWidth" => self
                .width
                .map(|v| Value::Length(Length::from_emu(i64::from(v)))),
            "flipH" => self.flip_h.then_some(Value::Bool(true)),
            "flipV" => self.flip_v.then_some(Value::Bool(true)),
            "geometry" | "shape" => self.geometry.map(|v| Value::Text(geometry::name(v))),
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

#[derive(Default)]
pub(in crate::format::ppt) struct ParagraphStyle {
    font: Option<String>,
    east_asian: Option<String>,
    direction: Option<&'static str>,
    spacing: [Option<i16>; 3],
    pub(super) character: crate::format::ppt::elements::CharacterStyle,
    inherited: u32,
    pub(super) list: Option<String>,
    align: Option<&'static str>,
    indent: Option<i32>,
    margin: Option<i16>,
    tabs: Option<std::sync::Arc<litchi_ppt::text_edit::TextRuns>>,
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
        let (character, direct) = crate::format::ppt::elements::CharacterStyle::common(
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
            // The bare projection omits inherited false flags. Exclude
            // mixed flags here so they stay absent in both projections.
            inherited: !direct
                & (!7
                    | u32::from(shared.character.bold.is_some())
                    | (u32::from(shared.character.italic.is_some()) << 1)
                    | (u32::from(shared.character.underline.is_some()) << 2)),
            font,
            east_asian,
            direction: style.direction.map(|v| match v {
                litchi_ppt::text_run::ParagraphTextDirection::LeftToRight => "ltr",
                litchi_ppt::text_run::ParagraphTextDirection::RightToLeft => "rtl",
            }),
            spacing: [style.line, style.before, style.after],
            tabs: index.and_then(|_| body.tab_stops().map(|_| std::sync::Arc::clone(&body))),
            list,
            align,
            indent,
            margin,
            level: style.level,
        })
    }

    pub(super) fn effective(&self, key: &str) -> Option<Value<'static>> {
        // [MS-PPT] 2.9.15 CFMasks. Only expose the shared value when
        // no character run supplies a direct override.
        let mask = match key {
            "bold" => 1,
            "italic" => 2,
            "underline" => 4,
            "font" | "font.latin" => 0x0001_0000,
            "size" => 0x0002_0000,
            "color" => 0x0004_0000,
            "font.ea" => 0x0020_0000,
            _ => return None,
        };
        if self.inherited & mask == 0 {
            return None;
        }
        if key == "underline" {
            let token = match self.value(key) {
                Some(Value::Token(t)) => t,
                _ => "none",
            };
            return Some(Value::Text(Cow::Borrowed(token)));
        }
        self.value(key).or(match key {
            "bold" | "italic" => Some(Value::Bool(false)),
            _ => None,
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
            "tabs" => Some(Value::List(Cow::Owned(
                self.tabs
                    .as_ref()?
                    .tab_stops()?
                    .iter()
                    .map(|s| {
                        let pos = i32::from(s.position) * 5;
                        let length = if pos % 2 == 0 && (-63360..=63360).contains(&pos) {
                            (pos / 2).to_string()
                        } else {
                            format!("{}pt", f64::from(s.position) / 8.)
                        };
                        format!(
                            "{length}{}",
                            ["", ":center", ":right", ":decimal"][usize::from(s.alignment)]
                        )
                    })
                    .collect(),
            ))),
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dense_slide_indexes_only_the_current_group_of_shape_ids() {
        let mut builder = litchi_ppt::Builder::new();
        let number = builder.add_slide().unwrap();
        for _ in 0..520 {
            builder.add_textbox(number, 0, 0, 200, 40, "Text").unwrap();
        }
        let reader = builder.build().unwrap().presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let shapes = drawing.shapes();
        let first = shapes.first().unwrap().id();
        let boundary = (first / 256 + 1) * 256;
        let cache = SlideStyles::default();
        cache.read(&slide, first, &reader).unwrap();
        assert!(cache.0.lock().unwrap().as_ref().unwrap().styles.is_none());

        // Cross both boundaries, then revisit an evicted group.
        for id in [
            boundary - 1,
            boundary,
            boundary + 255,
            boundary + 256,
            first,
        ] {
            let style = cache.read(&slide, id, &reader).unwrap();
            let direct = ShapeStyle::read(&slide, id, &reader).unwrap();
            assert_eq!(style.geometry, direct.geometry);
            assert_eq!(style.direct, direct.direct);
            let guard = cache.0.lock().unwrap();
            let styles = guard.as_ref().unwrap().styles.as_ref().unwrap();
            assert!(styles.contains_key(&id));
            assert!(styles.len() <= 256);
            assert!(styles.keys().all(|key| key / 256 == id / 256));
        }
    }
}
