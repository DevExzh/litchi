//! The Word 2010 text effects of runs: outline, fill, shadow, glow and
//! reflection.
//!
//! Every effect is one text value whose fields are separated by `;` (by `-`
//! when there is no `;`). `none` switches the effect off. An edit keeps what
//! the value does not name, such as the line join of an outline.

use std::borrow::Cow;

use litchi_docx::properties::{EffectElement as Element, TextEffects};
use litchi_docx::run_effects::EffectKind;

use super::{direct, text};
use crate::node::Value;
use crate::value::{Base, Color, ColorContext, Scalar, TransformKind};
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

/// The names of Word are those of the values.
const DASHES: &str = "solid, dot, sysDot, dash, sysDash, lgDash, dashDot, sysDashDot, lgDashDot, \
                      lgDashDotDot, sysDashDotDot";
/// The values of the caps with the names Word stores.
const CAPS: [(&str, &str); 3] = [("flat", "flat"), ("round", "rnd"), ("square", "sq")];
const PATHS: [(&str, &str); 3] = [("radial:", "circle"), ("rect:", "rect"), ("path:", "shape")];
const TRANSFORMS: [&str; 7] = [
    "tint", "shade", "hueMod", "satMod", "satOff", "lumMod", "lumOff",
];

/// The effects of Word without what a value states.
fn fresh(kind: EffectKind) -> &'static str {
    match kind {
        EffectKind::Glow => r#"<glow rad="0"/>"#,
        EffectKind::Shadow => {
            r#"<shadow blurRad="0" dist="0" dir="0" sx="100000" sy="100000" kx="0" ky="0" algn="tl"/>"#
        },
        EffectKind::Reflection => {
            r#"<reflection blurRad="6350" stA="52000" stPos="0" endA="300" endPos="0" dist="0" dir="5400000" fadeDir="5400000" sx="100000" sy="-100000" kx="0" ky="0" algn="bl"/>"#
        },
        EffectKind::TextOutline => {
            r#"<textOutline w="0" cap="flat" cmpd="sng" algn="ctr"><noFill/><prstDash val="solid"/></textOutline>"#
        },
        _ => "<textFill/>",
    }
}

/// The form Word writes for an effect that is switched off although a style
/// states it. Text always has a fill, so that one becomes a plain color.
fn off(kind: EffectKind) -> &'static str {
    match kind {
        EffectKind::Glow => r#"<glow rad="0"><srgbClr val="000000"/></glow>"#,
        EffectKind::Shadow => {
            r#"<shadow blurRad="0" dist="0" dir="0" sx="0" sy="0" kx="0" ky="0" algn="none"><srgbClr val="000000"/></shadow>"#
        },
        EffectKind::Reflection => {
            r#"<reflection blurRad="0" stA="0" stPos="0" endA="0" endPos="0" dist="0" dir="0" fadeDir="0" sx="0" sy="0" kx="0" ky="0" algn="none"/>"#
        },
        EffectKind::TextOutline => {
            r#"<textOutline w="0" cap="flat" cmpd="sng" algn="ctr"><noFill/><prstDash val="solid"/><round/></textOutline>"#
        },
        _ => r#"<textFill><solidFill><srgbClr val="000000"/></solidFill></textFill>"#,
    }
}

fn element(xml: &str) -> Element {
    Element::parse(xml).unwrap_or_default()
}

fn stated(effects: &TextEffects, kind: EffectKind) -> Option<(Element, String)> {
    let element = effects.element(kind)?;
    let text = print(kind, &element)?;
    Some((element, text))
}

/// The value `get` reports for a stored effect.
pub(crate) fn read(effects: &TextEffects, kind: EffectKind) -> Option<Value<'static>> {
    // Runs without effects are the rule.
    if !effects.states(kind) {
        return None;
    }
    stated(effects, kind).map(|(_, text)| Value::Text(text.into()))
}

/// Whether adding the reported value to a new run stores the same effect.
pub(crate) fn replays(effects: &TextEffects, kind: EffectKind) -> bool {
    let Some((element, text)) = stated(effects, kind) else {
        return !effects.states(kind);
    };
    // The ways to switch an effect off differ only in what is not drawn.
    text == "none" || parse(kind, &text, None).is_ok_and(|built| same(&built, &element))
}

/// Whether two elements say the same, with their attributes in any order.
fn same(left: &Element, right: &Element) -> bool {
    left.name == right.name
        && left.attributes.len() == right.attributes.len()
        && left.children.len() == right.children.len()
        && (left.attributes.iter()).all(|(name, value)| right.get(name) == Some(value))
        && (left.children.iter().zip(&right.children)).all(|(left, right)| same(left, right))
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
    let current = stated(&run.text_effects, kind);
    let shown = current.as_ref().map(|(_, text)| text.as_str());
    if is_none(word) {
        if kind != EffectKind::TextFill && shown == Some("none") {
            return Ok(());
        }
        let everywhere = inherited == "*"
            || run.style.as_deref().is_some_and(|style| {
                !inherited.is_empty() && inherited.split(MARK).any(|id| id == style)
            });
        if !everywhere {
            run.text_effects.remove(kind);
            return Ok(());
        }
        let mut effect = element(off(kind));
        if kind == EffectKind::TextFill
            && let Some(Value::Color(color)) =
                (run.color.as_ref()).map(crate::format::docx::props::word_color)
            && let Base::Rgb(rgb) = color.base()
        {
            effect.children[0].children[0].set("val", hex(rgb));
        }
        return set(run, &effect);
    }
    if shown == Some(raw) {
        return Ok(());
    }
    let current = current
        .filter(|(_, text)| text != "none")
        .map(|(element, _)| element);
    let effect = parse(kind, raw, current.as_ref())?;
    if current.is_some_and(|current| same(&current, &effect)) {
        return Ok(());
    }
    set(run, &effect)
}

fn invalid(message: impl Into<Cow<'static, str>>) -> Error {
    Error::new(Code::InvalidValue, message)
}

fn set(run: &mut direct::Run, effect: &Element) -> Result<()> {
    run.text_effects
        .set_element(effect)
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
        kind == EffectKind::TextFill || stated(effects, kind).is_none_or(|(_, text)| text != "none")
    })
}

pub(crate) fn switches_off(value: &PropValue<'_>) -> bool {
    is_none_value(value)
}

/// Whether a caller's value holds the internal separator.
pub(super) fn is_marked(value: &PropValue<'_>) -> bool {
    matches!(value, PropValue::Text(text) if text.contains(MARK))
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

fn hex(rgb: crate::value::Rgba) -> String {
    format!("{:02X}{:02X}{:02X}", rgb.red(), rgb.green(), rgb.blue())
}

fn child(name: &str, attributes: &[(&str, &str)], children: Vec<Element>) -> Element {
    let attributes = attributes
        .iter()
        .map(|(name, value)| ((*name).to_owned(), (*value).to_owned()))
        .collect();
    Element {
        name: name.to_owned(),
        attributes,
        children,
    }
}

/// A color to store without its opacity, which is a number of its own when
/// the color has one.
fn color(text: &str) -> Result<(Element, Option<u32>)> {
    let color = Color::parse(text, ColorContext::Drawing).map_err(Error::from)?;
    let mut opacity = None;
    let (name, value) = match color.base() {
        Base::Rgb(rgb) => {
            if !rgb.is_opaque() {
                opacity = Some((f64::from(rgb.alpha()) * 100_000.0 / 255.0).round() as u32);
            }
            ("srgbClr", hex(rgb))
        },
        Base::Scheme(scheme) => ("schemeClr", scheme.drawing_token().to_owned()),
        _ => {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "a Word text effect takes an RGB or a theme color",
            ));
        },
    };
    let mut stored = child(name, &[("val", &value)], Vec::new());
    for transform in color.transforms() {
        let (name, value) = (transform.kind().name(), transform.value());
        if transform.kind() == TransformKind::Alpha {
            opacity = Some(value.unsigned_abs());
        } else if !TRANSFORMS.contains(&name) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                format!("Word text effects have no `{name}` color transform"),
            ));
        } else if value < 0 && !name.ends_with("Off") {
            return Err(invalid(format!("`{name}` cannot be negative")));
        } else {
            let value = value.to_string();
            stored
                .children
                .push(child(name, &[("val", &value)], Vec::new()));
        }
    }
    Ok((stored, opacity))
}

/// The element of a color, or `current` when it already means that color.
/// Word stores the transparency, in front of the other transforms.
fn colored(mut color: Element, opacity: u32, current: Option<&Element>) -> Element {
    if opacity < OPAQUE {
        let value = (OPAQUE - opacity).to_string();
        let alpha = child("alpha", &[("val", &value)], Vec::new());
        color.children.insert(0, alpha);
    }
    match current {
        Some(current) if project(current) == project(&color) => current.clone(),
        _ => color,
    }
}

/// The color of a shadow or glow, whose opacity is the field at `index`.
fn set_color(effect: &mut Element, fields: &[&str], index: usize, default: f64) -> Result<()> {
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
    effect.children = vec![colored(color, opacity, effect.children.first())];
    Ok(())
}

fn parse(kind: EffectKind, text: &str, current: Option<&Element>) -> Result<Element> {
    let fields = fields(text);
    let (max, form) = match kind {
        EffectKind::Glow => (3, "color;radius;opacity"),
        EffectKind::Shadow => (5, "color;blur;angle;distance;opacity"),
        EffectKind::TextOutline => (4, "width;fill;dash;cap"),
        _ => (usize::MAX, "a value"),
    };
    if fields.len() > max || fields.iter().any(|field| field.is_empty()) {
        return Err(invalid(format!("expected {form} or none")));
    }
    let mut effect = current.map_or_else(|| element(fresh(kind)), Element::clone);
    let mut set = |name: &str, value: u32| effect.set(name, value.to_string());
    match kind {
        EffectKind::Glow => {
            set("rad", field(&fields, 1, LENGTH, 8.0, "radius")?);
            set_color(&mut effect, &fields, 2, 75.0)?;
        },
        EffectKind::Shadow => {
            set("blurRad", field(&fields, 1, LENGTH, 4.0, "blur")?);
            set("dir", field(&fields, 2, ANGLE, 45.0, "angle")?);
            set("dist", field(&fields, 3, LENGTH, 3.0, "distance")?);
            set_color(&mut effect, &fields, 4, 40.0)?;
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
            set("endPos", size);
        },
        EffectKind::TextOutline => {
            set("w", field(&fields, 0, LENGTH, 0.0, "outline width")?);
            let (mut dash, mut cap) = (None, None);
            for text in fields.iter().skip(2) {
                let mut dashes = DASHES.split(", ");
                if let Some(value) = dashes.find(|name| name.eq_ignore_ascii_case(text))
                    && dash.is_none()
                {
                    dash = Some(value);
                } else if let Some((_, value)) =
                    (CAPS.iter()).find(|(name, _)| name.eq_ignore_ascii_case(text))
                    && cap.is_none()
                {
                    cap = Some(*value);
                } else {
                    return Err(invalid(format!(
                        "`{text}` is not one dash ({DASHES}) or one cap (flat, round, square) of \
                         an outline"
                    )));
                }
            }
            let text = fields.get(1).copied().unwrap_or("000000");
            let old = effect.children.iter().position(is_fill);
            let fill = fill(text, ',', old.map(|index| &effect.children[index]))?;
            match old {
                Some(index) => effect.children[index] = fill,
                None => effect.children.insert(0, fill),
            }
            let (dash, cap) = (dash.unwrap_or("solid"), cap.unwrap_or("flat"));
            match effect.children.iter_mut().find(|c| c.name == "prstDash") {
                Some(old) => old.set("val", dash.to_owned()),
                None if dash != "solid" => {
                    let dash = child("prstDash", &[("val", dash)], Vec::new());
                    effect.children.insert(1, dash);
                },
                None => {},
            }
            if effect.get("cap").unwrap_or("flat") != cap {
                effect.set("cap", cap.to_owned());
            }
        },
        _ => {
            let legacy = !text.contains(';')
                && text.contains('-')
                && Color::parse(text, ColorContext::Drawing).is_err();
            let separator = if legacy { '-' } else { ';' };
            effect.children = vec![if text.eq_ignore_ascii_case("noFill") {
                child("noFill", &[], Vec::new())
            } else {
                fill(text, separator, effect.children.first())?
            }];
        },
    }
    Ok(effect)
}

fn is_fill(element: &Element) -> bool {
    matches!(element.name.as_str(), "noFill" | "solidFill" | "gradFill")
}

fn even(index: usize, count: usize) -> u32 {
    (index as f64 * 100_000.0 / (count - 1) as f64).round() as u32
}

/// A color, or the colors of a gradient with its angle or path.
fn fill(text: &str, separator: char, current: Option<&Element>) -> Result<Element> {
    let path = PATHS.iter().find(|(prefix, _)| {
        let head = text.get(..prefix.len());
        head.is_some_and(|head| head.eq_ignore_ascii_case(prefix))
    });
    let body = path.map_or(text, |(prefix, _)| &text[prefix.len()..]);
    let mut parts = split(body, separator);
    if path.is_none() && parts.len() == 1 {
        let (color, opacity) = color(parts[0])?;
        let old = current.filter(|old| old.name == "solidFill");
        let old = old.and_then(|old| old.children.first());
        let color = colored(color, opacity.unwrap_or(OPAQUE), old);
        return Ok(child("solidFill", &[], vec![color]));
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
    let old = current.filter(|old| old.name == "gradFill");
    let old = |name: &str| old?.children.iter().find(|child| child.name == name);
    let old_stops = old("gsLst").map_or(&[][..], |list| &list.children);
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
        let old = old_stops.get(index).and_then(|old| old.children.first());
        let color = colored(color, opacity.unwrap_or(OPAQUE), old);
        stops.push(child("gs", &[("pos", &position.to_string())], vec![color]));
    }
    let shade = match path {
        None => {
            let angle = (angle.unwrap_or(0) % (360 * 60_000)).to_string();
            let mut line = old("lin").map_or_else(
                || child("lin", &[("ang", ""), ("scaled", "0")], Vec::new()),
                Element::clone,
            );
            line.set("ang", angle);
            line
        },
        Some((_, kind)) => match old("path") {
            Some(old) if old.get("path") == Some(kind) => old.clone(),
            _ => {
                let center = ["l", "t", "r", "b"].map(|side| (side, "50000"));
                let center = child("fillToRect", &center, Vec::new());
                child("path", &[("path", kind)], vec![center])
            },
        },
    };
    let stops = child("gsLst", &[], stops);
    Ok(child("gradFill", &[], vec![stops, shade]))
}

// ---------------------------------------------------------------------------
// Printing stored effects
// ---------------------------------------------------------------------------

/// A number the element states, `0` without one, `None` when it is not one.
fn stored(element: &Element, name: &str) -> Option<u32> {
    element.get(name).map_or(Some(0), |text| text.parse().ok())
}

/// The color without its transparency, and its opacity.
fn project(color: &Element) -> Option<(String, u32)> {
    let value = color.get("val")?;
    let scheme = color.name == "schemeClr";
    let mut text = if scheme {
        value.to_owned()
    } else {
        format!("#{value}")
    };
    let mut opacity = OPAQUE;
    for transform in &color.children {
        let value = transform.get("val")?;
        match transform.name.as_str() {
            "alpha" => opacity = OPAQUE.saturating_sub(value.parse().ok()?),
            // The value has no word for an absolute saturation or luminance.
            "sat" | "lum" => {},
            name if TRANSFORMS.contains(&name) => {
                for part in ["+", name, "=", value] {
                    text.push_str(part);
                }
            },
            _ => return None,
        }
    }
    let known = match color.name.as_str() {
        "srgbClr" => value.len() == 6,
        _ => scheme,
    };
    let color = Color::parse(&text, ColorContext::Drawing).ok()?;
    let known = known && matches!(color.base(), Base::Scheme(_)) == scheme;
    known.then(|| (color.to_string(), opacity))
}

/// `value / scale` with the digits that read back as `value`.
fn decimal(value: u32, scale: f64) -> String {
    let exact = f64::from(value) / scale;
    let short = (exact * 100.0).round() / 100.0;
    let short = if (short * scale).round() == f64::from(value) {
        short
    } else {
        (exact * 1e6).round() / 1e6
    };
    short.to_string()
}

fn color_text(color: Option<&Element>) -> Option<String> {
    let Some(color) = color else {
        return Some("#000000".into());
    };
    let (mut text, opacity) = project(color)?;
    if opacity < OPAQUE {
        text.push_str("+alpha");
        if opacity % 1_000 == 0 {
            text.push_str(&(opacity / 1_000).to_string());
        } else {
            text.push('=');
            text.push_str(&opacity.to_string());
        }
    }
    Some(text)
}

fn fill_text(fill: &Element, separator: char) -> Option<String> {
    match fill.name.as_str() {
        "noFill" => return Some("noFill".into()),
        "solidFill" => return color_text(fill.children.first()),
        "gradFill" => {},
        _ => return None,
    }
    let part = |name: &str| fill.children.iter().find(|child| child.name == name);
    let mut text = String::new();
    if let Some(path) = part("path") {
        let kind = path.get("path").unwrap_or("shape");
        text.push_str(PATHS.iter().find(|(_, stored)| *stored == kind)?.0);
    }
    let stops = &part("gsLst")?.children;
    let mut positions = Vec::with_capacity(stops.len());
    for stop in stops {
        positions.push(stored(stop, "pos")?);
    }
    let count = positions.len();
    if count < 2 {
        return None;
    }
    let mut numbered = positions.iter().enumerate();
    let spaced = numbered.all(|(index, position)| *position == even(index, count));
    for (index, stop) in stops.iter().enumerate() {
        if index > 0 {
            text.push(separator);
        }
        text.push_str(&color_text(stop.children.first())?);
        if !spaced {
            text.push('@');
            text.push_str(&decimal(positions[index], PERCENT));
        }
    }
    if part("path").is_none() {
        let angle = part("lin").map_or(Some(0), |line| stored(line, "ang"))?;
        text.push(separator);
        text.push_str(&decimal(angle, DEGREE));
    }
    Some(text)
}

/// The value of an effect, `None` when it holds something without a value.
fn print(kind: EffectKind, effect: &Element) -> Option<String> {
    let number = |name: &str, scale: f64| Some(decimal(stored(effect, name)?, scale));
    let is_zero = |name: &str| effect.get(name).is_none_or(|value| value == "0");
    let none = || Some("none".to_owned());
    let mut parts = Vec::with_capacity(5);
    match kind {
        EffectKind::Glow | EffectKind::Shadow => {
            let glow = kind == EffectKind::Glow;
            let hidden = |name: &str| effect.get(name) == Some("0");
            if glow && is_zero("rad") || !glow && hidden("sx") && hidden("sy") {
                return none();
            }
            let (color, opacity) = project(effect.children.first()?)?;
            parts.push(color);
            if glow {
                parts.push(number("rad", EMU)?);
            } else {
                parts.push(number("blurRad", EMU)?);
                parts.push(number("dir", DEGREE)?);
                parts.push(number("dist", EMU)?);
            }
            parts.push(decimal(opacity, PERCENT));
        },
        EffectKind::Reflection if is_zero("stA") && is_zero("endPos") => return none(),
        EffectKind::Reflection => parts.push(match stored(effect, "endPos")? {
            55_000 => "tight".into(),
            90_000 => "half".into(),
            100_000 => "full".into(),
            size => decimal(size, PERCENT),
        }),
        EffectKind::TextOutline => {
            let fill = match effect.children.iter().find(|child| is_fill(child)) {
                Some(fill) if fill.name != "noFill" => fill,
                _ => return none(),
            };
            parts.push(number("w", EMU)? + "pt");
            parts.push(fill_text(fill, ',')?);
            let dash = effect.children.iter().find(|c| c.name == "prstDash");
            let dash = dash.and_then(|dash| dash.get("val")).unwrap_or("solid");
            if !DASHES.split(", ").any(|name| name == dash) {
                return None;
            }
            if dash != "solid" {
                parts.push(dash.to_owned());
            }
            let cap = effect.get("cap").unwrap_or("flat");
            let (name, _) = CAPS.iter().find(|(_, stored)| *stored == cap)?;
            if *name != "flat" {
                parts.push((*name).to_owned());
            }
        },
        _ => return fill_text_of(effect),
    }
    Some(parts.join(";"))
}

fn fill_text_of(effect: &Element) -> Option<String> {
    match effect.children.first() {
        Some(fill) => fill_text(fill, ';'),
        None => Some("#000000".into()),
    }
}

#[cfg(test)]
mod tests;
