//! The Word 2010 text effects of runs: outline, fill, shadow, glow and
//! reflection.
//!
//! Every effect is one text value whose fields are separated by `;` (by `-`
//! when there is no `;`). `none` switches the effect off. An edit keeps what
//! the value does not name, such as the line join of an outline.

use std::borrow::Cow;
use std::fmt::Write as _;

use litchi_docx::properties::TextEffects;
use litchi_docx::run_effects::{
    Color as Stored, ColorTransform, CompoundLine, Effect, EffectKind, Fill, Glow, Gradient,
    GradientStop, LineCap, LineDash, LineJoin, PathKind, PenAlignment, RectAlignment, Reflection,
    RelativeRect, RgbColor, SchemeColor, SchemeColorValue as Slot, Shade, Shadow, TextFill,
    TextOutline,
};

use super::{direct, text};
use crate::node::Value;
use crate::value::{Base, Color, ColorContext, Scalar, Scheme, Transform, TransformKind};
use crate::{Code, Error, PropValue, Result};

const EMU: f64 = 12_700.0;
const DEGREE: f64 = 60_000.0;
const PERCENT: f64 = 1_000.0;
const OPAQUE: u32 = 100_000;
/// Separates `none` from the character styles that state the effect. No value
/// of a caller holds it.
const MARK: char = '\0';
const EVERYWHERE: &str = "none\0*";
/// `none` for a place that inherits the effect.
pub(crate) static OFF: PropValue<'static> = PropValue::Text(Cow::Borrowed(EVERYWHERE));

pub(crate) const KEYS: [(&str, EffectKind); 5] = [
    ("textOutline", EffectKind::TextOutline),
    ("textFill", EffectKind::TextFill),
    ("w14shadow", EffectKind::Shadow),
    ("w14glow", EffectKind::Glow),
    ("w14reflection", EffectKind::Reflection),
];

const DASHES: [(&str, LineDash); 11] = [
    ("solid", LineDash::Solid),
    ("dot", LineDash::Dot),
    ("sysDot", LineDash::SysDot),
    ("dash", LineDash::Dash),
    ("sysDash", LineDash::SysDash),
    ("lgDash", LineDash::LargeDash),
    ("dashDot", LineDash::DashDot),
    ("sysDashDot", LineDash::SysDashDot),
    ("lgDashDot", LineDash::LargeDashDot),
    ("lgDashDotDot", LineDash::LargeDashDotDot),
    ("sysDashDotDot", LineDash::SysDashDotDot),
];
const CAPS: [(&str, LineCap); 3] = [
    ("flat", LineCap::Flat),
    ("round", LineCap::Round),
    ("square", LineCap::Square),
];
const PATHS: [(&str, PathKind); 3] = [
    ("radial:", PathKind::Circle),
    ("rect:", PathKind::Rect),
    ("path:", PathKind::Shape),
];
const SLOTS: [(Slot, Scheme); 17] = [
    (Slot::Background1, Scheme::Background1),
    (Slot::Text1, Scheme::Text1),
    (Slot::Background2, Scheme::Background2),
    (Slot::Text2, Scheme::Text2),
    (Slot::Dark1, Scheme::Dark1),
    (Slot::Light1, Scheme::Light1),
    (Slot::Dark2, Scheme::Dark2),
    (Slot::Light2, Scheme::Light2),
    (Slot::Accent1, Scheme::Accent1),
    (Slot::Accent2, Scheme::Accent2),
    (Slot::Accent3, Scheme::Accent3),
    (Slot::Accent4, Scheme::Accent4),
    (Slot::Accent5, Scheme::Accent5),
    (Slot::Accent6, Scheme::Accent6),
    (Slot::Hyperlink, Scheme::Hyperlink),
    (Slot::FollowedHyperlink, Scheme::FollowedHyperlink),
    (Slot::Placeholder, Scheme::Placeholder),
];

/// The value `get` reports for a stored effect.
pub(crate) fn read(effects: &TextEffects, kind: EffectKind) -> Option<Value<'static>> {
    // Runs without effects are the rule.
    if !effects.states(kind) {
        return None;
    }
    print(&effects.get(kind)?).map(|text| Value::Text(text.into()))
}

/// Whether adding the reported value to a new run stores the same effect.
pub(crate) fn replays(effects: &TextEffects, kind: EffectKind) -> bool {
    let Some(effect) = effects.get(kind) else {
        return !effects.states(kind);
    };
    let Some(text) = print(&effect) else {
        return false;
    };
    // The ways to switch an effect off differ only in what is not drawn.
    if text == "none" {
        return true;
    }
    let built = parse(kind, &text, None).ok();
    built.as_ref() == Some(&effect)
}

pub(super) fn apply(
    run: &mut direct::Run,
    kind: EffectKind,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    let Some(raw) = text(value)? else {
        run.text_effects.remove(kind);
        return Ok(());
    };
    let raw = raw.trim();
    let (word, inherited) = raw.split_once(MARK).unwrap_or((raw, ""));
    let current = run.text_effects.get(kind);
    if is_none(word) {
        if kind != EffectKind::TextFill
            && current.as_ref().and_then(print).as_deref() == Some("none")
        {
            return Ok(());
        }
        let stated = inherited == "*"
            || run.style.as_deref().is_some_and(|style| {
                !inherited.is_empty() && inherited.split(MARK).any(|id| id == style)
            });
        return match off(kind, run.color.as_ref()).filter(|_| stated) {
            Some(effect) => set(run, effect),
            None => {
                run.text_effects.remove(kind);
                Ok(())
            },
        };
    }
    if current.as_ref().and_then(print).as_deref() == Some(raw) {
        return Ok(());
    }
    let effect = parse(kind, raw, current.as_ref())?;
    set(run, effect)
}

fn invalid(message: impl Into<Cow<'static, str>>) -> Error {
    Error::new(Code::InvalidValue, message)
}

fn set(run: &mut direct::Run, effect: Effect) -> Result<()> {
    run.text_effects
        .set(effect)
        .map_err(|error| invalid(error.to_string()))
}

fn is_none(text: &str) -> bool {
    text.eq_ignore_ascii_case("none") || text.eq_ignore_ascii_case("false")
}

fn is_none_value(value: &PropValue<'_>) -> bool {
    match value {
        PropValue::Text(text) => is_none(text.trim()),
        PropValue::Bool(on) => !on,
        _ => false,
    }
}

/// `none` for a new run or style. It states the absence of the effect itself,
/// as whether something else supplies the effect is not known yet. Text
/// without a fill of its own just has none.
pub(crate) fn for_new(
    kind: EffectKind,
    value: &PropValue<'_>,
) -> Option<&'static PropValue<'static>> {
    (kind != EffectKind::TextFill && is_none_value(value)).then_some(&OFF)
}

/// Give a `none` of `set` the places its effect is inherited from: every
/// target, or the runs with one of the character `styles`.
pub(crate) fn for_inherited(value: &mut PropValue<'_>, everywhere: bool, styles: &[&str]) {
    if everywhere {
        *value = PropValue::from(EVERYWHERE);
    } else if !styles.is_empty() {
        let mut text = String::from("none");
        for style in styles {
            text.push(MARK);
            text.push_str(style);
        }
        *value = PropValue::from(text);
    }
}

/// The same for an entry of a run or paragraph registry.
pub(crate) fn for_new_entry(
    access: crate::registry::Access<super::Setter>,
    value: &PropValue<'_>,
) -> Option<&'static PropValue<'static>> {
    use super::{Setter, character::Character};
    use crate::registry::Access;
    match access {
        Access::Add(Setter::Character(Character::Effect(kind)))
        | Access::SetAndAdd(Setter::Character(Character::Effect(kind))) => for_new(kind, value),
        _ => None,
    }
}

/// Whether formatting switches the effect on, off or does not state it.
pub(crate) fn state(effects: &TextEffects, kind: EffectKind) -> Option<bool> {
    effects.states(kind).then(|| {
        kind == EffectKind::TextFill
            || effects.get(kind).as_ref().and_then(print).as_deref() != Some("none")
    })
}

pub(crate) fn switches_off(value: &PropValue<'_>) -> bool {
    is_none_value(value)
}

/// Whether a caller's value holds the internal separator.
pub(super) fn is_marked(value: &PropValue<'_>) -> bool {
    matches!(value, PropValue::Text(text) if text.contains(MARK))
}

/// The form Word writes for an effect that is switched off although a style
/// states it. Text always has a fill, so that one becomes a plain color.
fn off(kind: EffectKind, color: Option<&direct::Color>) -> Option<Effect> {
    let black = || Some(Stored::Rgb(RgbColor::new([0; 3])));
    Some(match kind {
        EffectKind::Glow => Effect::Glow(Glow {
            color: black(),
            radius: Some(0),
        }),
        EffectKind::Shadow => Effect::Shadow(Shadow {
            color: black(),
            blur_radius: Some(0),
            distance: Some(0),
            direction: Some(0),
            scale_x: Some(0),
            scale_y: Some(0),
            skew_x: Some(0),
            skew_y: Some(0),
            alignment: Some(RectAlignment::None),
        }),
        EffectKind::Reflection => Effect::Reflection(Reflection {
            blur_radius: Some(0),
            start_alpha: Some(0),
            start_position: Some(0),
            end_alpha: Some(0),
            end_position: Some(0),
            distance: Some(0),
            direction: Some(0),
            fade_direction: Some(0),
            scale_x: Some(0),
            scale_y: Some(0),
            skew_x: Some(0),
            skew_y: Some(0),
            alignment: Some(RectAlignment::None),
        }),
        EffectKind::TextOutline => Effect::TextOutline(TextOutline {
            fill: Some(Fill::NoFill),
            join: Some(LineJoin::Round),
            ..outline(0)
        }),
        EffectKind::TextFill => {
            let rgb = match color.map(crate::format::docx::props::word_color) {
                Some(Value::Color(color)) => match color.base() {
                    Base::Rgb(rgb) => [rgb.red(), rgb.green(), rgb.blue()],
                    _ => [0; 3],
                },
                _ => [0; 3],
            };
            Effect::TextFill(TextFill {
                fill: Some(Fill::Solid(Some(Stored::Rgb(RgbColor::new(rgb))))),
            })
        },
        _ => return None,
    })
}

fn outline(width: u64) -> TextOutline {
    TextOutline {
        fill: None,
        dash: Some(LineDash::Solid),
        join: None,
        width: Some(width),
        cap: Some(LineCap::Flat),
        compound: Some(CompoundLine::Single),
        alignment: Some(PenAlignment::Center),
    }
}

// ---------------------------------------------------------------------------
// Reading values
// ---------------------------------------------------------------------------

/// The parts of a value. Color functions such as `rgb(255,0,0)` stay whole.
fn split(text: &str, separator: char) -> Vec<&str> {
    let mut depth = 0_usize;
    text.split(|c| {
        match c {
            '(' => depth += 1,
            ')' => depth = depth.saturating_sub(1),
            _ => {},
        }
        depth == 0 && c == separator
    })
    .map(str::trim)
    .collect()
}

fn fields(text: &str) -> Vec<&str> {
    if text.contains(';') || Color::parse(text, ColorContext::Drawing).is_ok() {
        split(text, ';')
    } else {
        split(text, '-')
    }
}

fn number(text: &str, unit: &str, scale: f64, max: f64) -> Option<u32> {
    let number = text.strip_suffix(unit).unwrap_or(text).trim_end();
    // Rust also reads `inf`, `nan` and exponents.
    let plain = number.bytes().all(|b| b.is_ascii_digit() || b == b'.');
    let number = number.parse::<f64>().ok().filter(|n| plain && *n <= max)?;
    Some((number * scale).round() as u32)
}

fn field(
    fields: &[&str],
    index: usize,
    (unit, scale, max): (&str, f64, f64),
    default: f64,
    name: &str,
) -> Result<u32> {
    match fields.get(index) {
        None => Ok((default * scale) as u32),
        Some(text) => number(text, unit, scale, max)
            .ok_or_else(|| invalid(format!("the {name} must be a number from 0 to {max}"))),
    }
}

const LENGTH: (&str, f64, f64) = ("pt", EMU, 1584.0);
const ANGLE: (&str, f64, f64) = ("deg", DEGREE, 359.99999);
const SHARE: (&str, f64, f64) = ("%", PERCENT, 100.0);

/// A color to store, with its opacity as a separate number when it has one.
fn color(text: &str) -> Result<(Stored, Option<u32>)> {
    let color = Color::parse(text, ColorContext::Drawing).map_err(Error::from)?;
    let mut opacity = None;
    let mut transforms = Vec::new();
    for transform in color.transforms() {
        let value = transform.value();
        let positive = || {
            u32::try_from(value)
                .map_err(|_| invalid(format!("`{}` cannot be negative", transform.kind().name())))
        };
        transforms.push(match transform.kind() {
            TransformKind::Alpha => {
                opacity = Some(positive()?);
                continue;
            },
            TransformKind::Tint => ColorTransform::Tint(positive()?),
            TransformKind::Shade => ColorTransform::Shade(positive()?),
            TransformKind::HueMod => ColorTransform::HueMod(positive()?),
            TransformKind::SatMod => ColorTransform::SaturationMod(positive()?),
            TransformKind::SatOff => ColorTransform::SaturationOffset(value),
            TransformKind::LumMod => ColorTransform::LuminanceMod(positive()?),
            TransformKind::LumOff => ColorTransform::LuminanceOffset(value),
            kind => {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "Word text effects have no `{}` color transform",
                        kind.name()
                    ),
                ));
            },
        });
    }
    let stored = match color.base() {
        Base::Rgb(rgb) => {
            if rgb.alpha() != 255 {
                opacity = Some((f64::from(rgb.alpha()) * 100_000.0 / 255.0).round() as u32);
            }
            Stored::Rgb(RgbColor {
                value: [rgb.red(), rgb.green(), rgb.blue()],
                transforms,
            })
        },
        Base::Scheme(scheme) => {
            let slot = SLOTS.iter().find(|(_, other)| *other == scheme);
            Stored::Scheme(SchemeColor {
                value: slot
                    .ok_or_else(|| invalid("this theme color is not known to Word"))?
                    .0,
                transforms,
            })
        },
        _ => {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "a Word text effect takes an RGB or a theme color",
            ));
        },
    };
    Ok((stored, opacity))
}

/// Word stores the transparency, in front of the other transforms.
fn with_opacity(mut color: Stored, opacity: u32) -> Stored {
    let (Stored::Rgb(RgbColor { transforms, .. }) | Stored::Scheme(SchemeColor { transforms, .. })) =
        &mut color;
    if opacity < OPAQUE {
        transforms.insert(0, ColorTransform::Alpha(OPAQUE - opacity));
    }
    color
}

/// `current` when it already means `next`.
fn keep(current: Option<&Stored>, next: Stored) -> Stored {
    match current {
        Some(current) if project(current) == project(&next) => current.clone(),
        _ => next,
    }
}

/// The color of a shadow or glow, whose opacity is the field at `index`.
fn effect_color(
    fields: &[&str],
    index: usize,
    default: f64,
    current: Option<&Stored>,
) -> Result<Stored> {
    let (color, own) = color(fields[0])?;
    let opacity = match own {
        Some(_) if fields.len() > index => {
            return Err(invalid(
                "the opacity is stated twice, in the color and in its own field",
            ));
        },
        Some(opacity) => opacity,
        None => field(fields, index, SHARE, default, "opacity")?,
    };
    Ok(keep(current, with_opacity(color, opacity)))
}

fn parse(kind: EffectKind, text: &str, current: Option<&Effect>) -> Result<Effect> {
    let fields = fields(text);
    let count = |max: usize, form: &str| {
        if fields.len() > max || fields.iter().any(|field| field.is_empty()) {
            return Err(invalid(format!("expected {form} or none")));
        }
        Ok(())
    };
    Ok(match kind {
        EffectKind::Glow => {
            count(3, "color;radius;opacity")?;
            let mut glow = match current {
                Some(Effect::Glow(glow)) => glow.clone(),
                _ => Glow::default(),
            };
            glow.color = Some(effect_color(&fields, 2, 75.0, glow.color.as_ref())?);
            glow.radius = Some(field(&fields, 1, LENGTH, 8.0, "radius")?.into());
            Effect::Glow(glow)
        },
        EffectKind::Shadow => {
            count(5, "color;blur;angle;distance;opacity")?;
            let fresh = Shadow {
                scale_x: Some(100_000),
                scale_y: Some(100_000),
                skew_x: Some(0),
                skew_y: Some(0),
                alignment: Some(RectAlignment::TopLeft),
                ..Shadow::default()
            };
            let mut shadow = match current {
                Some(Effect::Shadow(shadow)) if !is_hidden(shadow) => shadow.clone(),
                _ => fresh,
            };
            shadow.color = Some(effect_color(&fields, 4, 40.0, shadow.color.as_ref())?);
            shadow.blur_radius = Some(field(&fields, 1, LENGTH, 4.0, "blur")?.into());
            shadow.direction = Some(field(&fields, 2, ANGLE, 45.0, "angle")?);
            shadow.distance = Some(field(&fields, 3, LENGTH, 3.0, "distance")?.into());
            Effect::Shadow(shadow)
        },
        EffectKind::Reflection => {
            let size = match text.to_ascii_lowercase().as_str() {
                "tight" | "small" => 55_000,
                "half" | "true" => 90_000,
                "full" => 100_000,
                other => number(other, "%", PERCENT, 100.0)
                    .filter(|size| *size > 0)
                    .ok_or_else(|| {
                        invalid("a reflection is tight, half, full, a percentage above 0 or none")
                    })?,
            };
            let mut reflection = match current {
                Some(Effect::Reflection(reflection)) if !is_flat(reflection) => reflection.clone(),
                _ => Reflection {
                    blur_radius: Some(6_350),
                    start_alpha: Some(52_000),
                    start_position: Some(0),
                    end_alpha: Some(300),
                    end_position: None,
                    distance: Some(0),
                    direction: Some(5_400_000),
                    fade_direction: Some(5_400_000),
                    scale_x: Some(100_000),
                    scale_y: Some(-100_000),
                    skew_x: Some(0),
                    skew_y: Some(0),
                    alignment: Some(RectAlignment::BottomLeft),
                },
            };
            reflection.end_position = Some(size);
            Effect::Reflection(reflection)
        },
        EffectKind::TextOutline => {
            count(4, "width;fill;dash;cap")?;
            let width = field(&fields, 0, LENGTH, 0.0, "outline width")?;
            let mut line = match current {
                Some(Effect::TextOutline(line)) if !is_unlined(line) => line.clone(),
                _ => outline(0),
            };
            line.width = Some(width.into());
            line.fill = Some(match fields.get(1) {
                Some(text) => fill(text, ',', line.fill.as_ref())?,
                None => Fill::Solid(Some(Stored::Rgb(RgbColor::new([0; 3])))),
            });
            let (mut dash, mut cap) = (None, None);
            for text in fields.iter().skip(2) {
                if let Some(value) = named(&DASHES, text).filter(|_| dash.is_none()) {
                    dash = Some(value);
                } else if let Some(value) = named(&CAPS, text).filter(|_| cap.is_none()) {
                    cap = Some(value);
                } else {
                    return Err(invalid(format!(
                        "`{text}` is not one dash ({}) or one cap ({}) of an outline",
                        names(&DASHES),
                        names(&CAPS),
                    )));
                }
            }
            let dash = dash.unwrap_or(LineDash::Solid);
            if line.dash.unwrap_or(LineDash::Solid) != dash {
                line.dash = Some(dash);
            }
            let cap = cap.unwrap_or(LineCap::Flat);
            if line.cap.unwrap_or(LineCap::Flat) != cap {
                line.cap = Some(cap);
            }
            Effect::TextOutline(line)
        },
        EffectKind::TextFill => {
            let current = match current {
                Some(Effect::TextFill(fill)) => fill.fill.as_ref(),
                _ => None,
            };
            let fill = if text.eq_ignore_ascii_case("noFill") {
                Fill::NoFill
            } else {
                let legacy = !text.contains(';')
                    && Color::parse(text, ColorContext::Drawing).is_err()
                    && text.contains('-');
                fill(text, if legacy { '-' } else { ';' }, current)?
            };
            Effect::TextFill(TextFill { fill: Some(fill) })
        },
        _ => return Err(invalid("this is not a text effect")),
    })
}

fn named<T: Copy>(names: &[(&str, T)], text: &str) -> Option<T> {
    let found = names
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(text));
    found.map(|(_, value)| *value)
}

fn name_of<T: PartialEq>(names: &[(&'static str, T)], value: &T) -> &'static str {
    let found = names.iter().find(|(_, other)| other == value);
    found.map_or("", |(name, _)| name)
}

fn names<T>(names: &[(&str, T)]) -> String {
    let names: Vec<_> = names.iter().map(|(name, _)| *name).collect();
    names.join(", ")
}

fn even(index: usize, count: usize) -> u32 {
    (index as f64 * 100_000.0 / (count - 1) as f64).round() as u32
}

/// A color, or the colors of a gradient with its angle or path.
fn fill(text: &str, separator: char, current: Option<&Fill>) -> Result<Fill> {
    let path = PATHS.iter().find(|(prefix, _)| {
        let head = text.get(..prefix.len());
        head.is_some_and(|head| head.eq_ignore_ascii_case(prefix))
    });
    let body = path.map_or(text, |(prefix, _)| &text[prefix.len()..]);
    let mut parts = split(body, separator);
    if path.is_none() && parts.len() == 1 {
        let (color, opacity) = color(parts[0])?;
        let old = match current {
            Some(Fill::Solid(color)) => color.as_ref(),
            _ => None,
        };
        let color = with_opacity(color, opacity.unwrap_or(OPAQUE));
        return Ok(Fill::Solid(Some(keep(old, color))));
    }
    // Six and eight digits are a color.
    let angle = parts.last().filter(|last| {
        parts.len() > 2 && !matches!(last.len(), 6 | 8) && !last.contains(['#', '@'])
    });
    let angle = angle.and_then(|last| number(last, "deg", DEGREE, f64::MAX));
    if let Some(angle) = angle {
        if path.is_some() || angle > 360 * 60_000 {
            return Err(invalid(
                "a gradient takes one angle from 0 to 360, and none along a path",
            ));
        }
        parts.pop();
    }
    if parts.len() < 2 {
        return Err(invalid("a gradient takes two colors or more"));
    }
    if parts.len() > 10 {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "Word text gradients hold at most 10 colors",
        ));
    }
    let old = match current {
        Some(Fill::Gradient(gradient)) => Some(gradient),
        _ => None,
    };
    let mut stops = Vec::with_capacity(parts.len());
    for (index, part) in parts.iter().enumerate() {
        let (text, position) = match part.split_once('@') {
            Some((text, position)) => (
                text,
                number(position, "%", PERCENT, 100.0)
                    .ok_or_else(|| invalid("a gradient position is a percentage, 0 to 100"))?,
            ),
            None => (*part, even(index, parts.len())),
        };
        let (color, opacity) = color(text)?;
        let color = with_opacity(color, opacity.unwrap_or(OPAQUE));
        let old = old
            .and_then(|old| old.stops.get(index))
            .map(|old| &old.color);
        stops.push(GradientStop {
            position,
            color: keep(old, color),
        });
    }
    let old = old.and_then(|old| old.shade.as_ref());
    let shade = match (path, old) {
        (None, old) => Shade::Linear {
            angle: Some(angle.unwrap_or(0) % (360 * 60_000)),
            scaled: match old {
                Some(Shade::Linear { scaled, .. }) => *scaled,
                _ => Some(false),
            },
        },
        (Some((_, kind)), Some(old @ Shade::Path { path, .. })) if *path == Some(*kind) => {
            old.clone()
        },
        (Some((_, kind)), _) => Shade::Path {
            path: Some(*kind),
            fill_to: Some(CENTER),
        },
    };
    Ok(Fill::Gradient(Gradient {
        stops,
        shade: Some(shade),
    }))
}

const CENTER: RelativeRect = {
    let mut rect = RelativeRect {
        left: None,
        top: None,
        right: None,
        bottom: None,
    };
    rect.left = Some(50_000);
    rect.top = Some(50_000);
    rect.right = Some(50_000);
    rect.bottom = Some(50_000);
    rect
};

// ---------------------------------------------------------------------------
// Printing stored effects
// ---------------------------------------------------------------------------

/// The color without its transparency, and its opacity.
fn project(color: &Stored) -> (Color, u32) {
    let (mut result, transforms) = match color {
        Stored::Rgb(rgb) => {
            let [red, green, blue] = rgb.value;
            (Color::rgb(red, green, blue), &rgb.transforms)
        },
        Stored::Scheme(scheme) => {
            let slot = SLOTS.iter().find(|(slot, _)| *slot == scheme.value);
            let scheme_color = slot.map_or(Scheme::Text1, |(_, scheme)| *scheme);
            (Color::scheme(scheme_color), &scheme.transforms)
        },
    };
    let mut opacity = OPAQUE;
    for transform in transforms {
        let (kind, value) = match *transform {
            ColorTransform::Alpha(value) => {
                opacity = OPAQUE.saturating_sub(value);
                continue;
            },
            ColorTransform::Tint(value) => (TransformKind::Tint, i64::from(value)),
            ColorTransform::Shade(value) => (TransformKind::Shade, value.into()),
            ColorTransform::HueMod(value) => (TransformKind::HueMod, value.into()),
            ColorTransform::SaturationMod(value) => (TransformKind::SatMod, value.into()),
            ColorTransform::SaturationOffset(value) => (TransformKind::SatOff, value.into()),
            ColorTransform::LuminanceMod(value) => (TransformKind::LumMod, value.into()),
            ColorTransform::LuminanceOffset(value) => (TransformKind::LumOff, value.into()),
            // The value has no word for an absolute saturation or luminance.
            ColorTransform::Saturation(_) | ColorTransform::Luminance(_) => continue,
        };
        let transform = i32::try_from(value)
            .ok()
            .and_then(|value| Transform::new(kind, value));
        if let Some(next) = transform.and_then(|transform| result.with_transform(transform)) {
            result = next;
        }
    }
    (result, opacity)
}

/// `value / scale` with the digits that read back as `value`.
fn decimal(value: impl Into<u64>, scale: f64) -> f64 {
    let exact = value.into() as f64 / scale;
    let short = (exact * 100.0).round() / 100.0;
    if (short * scale).round() == (exact * scale).round() {
        short
    } else {
        (exact * 1e6).round() / 1e6
    }
}

fn percentage(value: u32) -> f64 {
    f64::from(value) / PERCENT
}

fn color_text(color: Option<&Stored>) -> String {
    let Some(color) = color else {
        return "#000000".into();
    };
    let (color, opacity) = project(color);
    let alpha = i32::try_from(opacity)
        .ok()
        .filter(|_| opacity < OPAQUE)
        .and_then(|value| Transform::new(TransformKind::Alpha, value));
    match alpha {
        Some(alpha) => format!("{color}+{alpha}"),
        None => color.to_string(),
    }
}

fn fill_text(fill: &Fill, separator: char) -> String {
    let gradient = match fill {
        Fill::NoFill => return "noFill".into(),
        Fill::Solid(color) => return color_text(color.as_ref()),
        Fill::Gradient(gradient) => gradient,
    };
    let mut text = String::new();
    if let Some(Shade::Path { path, .. }) = &gradient.shade {
        text.push_str(name_of(&PATHS, &path.unwrap_or(PathKind::Shape)));
    }
    let count = gradient.stops.len();
    let spaced = (gradient.stops.iter().enumerate())
        .all(|(index, stop)| count > 1 && stop.position == even(index, count));
    for (index, stop) in gradient.stops.iter().enumerate() {
        if index > 0 {
            text.push(separator);
        }
        text.push_str(&color_text(Some(&stop.color)));
        if !spaced {
            let _ = write!(text, "@{}", percentage(stop.position));
        }
    }
    match &gradient.shade {
        Some(Shade::Path { .. }) => {},
        Some(Shade::Linear { angle, .. }) => {
            let _ = write!(text, "{separator}{}", decimal(angle.unwrap_or(0), DEGREE));
        },
        None => {
            let _ = write!(text, "{separator}0");
        },
    }
    text
}

fn is_hidden(shadow: &Shadow) -> bool {
    shadow.scale_x == Some(0) && shadow.scale_y == Some(0)
}

fn is_flat(reflection: &Reflection) -> bool {
    reflection.start_alpha.unwrap_or(0) == 0 && reflection.end_position.unwrap_or(0) == 0
}

fn is_unlined(line: &TextOutline) -> bool {
    matches!(line.fill, None | Some(Fill::NoFill))
}

fn print(effect: &Effect) -> Option<String> {
    let points = |value: Option<u64>| decimal(value.unwrap_or(0), EMU);
    Some(match effect {
        Effect::Glow(glow) if glow.radius.unwrap_or(0) == 0 => "none".into(),
        Effect::Glow(glow) => {
            let (color, opacity) = project(glow.color.as_ref()?);
            format!("{color};{};{}", points(glow.radius), percentage(opacity))
        },
        Effect::Shadow(shadow) if is_hidden(shadow) => "none".into(),
        Effect::Shadow(shadow) => {
            let (color, opacity) = project(shadow.color.as_ref()?);
            format!(
                "{color};{};{};{};{}",
                points(shadow.blur_radius),
                decimal(shadow.direction.unwrap_or(0), DEGREE),
                points(shadow.distance),
                percentage(opacity)
            )
        },
        Effect::Reflection(reflection) if is_flat(reflection) => "none".into(),
        Effect::Reflection(reflection) => match reflection.end_position.unwrap_or(0) {
            55_000 => "tight".into(),
            90_000 => "half".into(),
            100_000 => "full".into(),
            size => percentage(size).to_string(),
        },
        Effect::TextOutline(line) if is_unlined(line) => "none".into(),
        Effect::TextOutline(line) => {
            let fill = fill_text(line.fill.as_ref()?, ',');
            let mut text = format!("{}pt;{fill}", points(line.width));
            if let Some(dash) = line.dash.filter(|dash| *dash != LineDash::Solid) {
                let _ = write!(text, ";{}", name_of(&DASHES, &dash));
            }
            if let Some(cap) = line.cap.filter(|cap| *cap != LineCap::Flat) {
                let _ = write!(text, ";{}", name_of(&CAPS, &cap));
            }
            text
        },
        Effect::TextFill(TextFill { fill: Some(fill) }) => fill_text(fill, ';'),
        Effect::TextFill(_) => "#000000".into(),
        _ => return None,
    })
}

#[cfg(test)]
mod tests;
