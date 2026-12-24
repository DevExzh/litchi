//! DrawingML paint and effect values shared by presentations and worksheets.
use super::chart::formatting::{color, color_name};
use super::presentation_values::decimal;
use litchi_drawingml::{chart::edit::formatting::Color, fill::Shadow};
use std::fmt::Write as _;

type LinearGradient = (Vec<Color>, Vec<u32>, u16);

fn scaled(text: &str, scale: f64, max: f64) -> Option<u32> {
    let n = text.trim().parse::<f64>().ok()?;
    (0.0..=max).contains(&n).then(|| (n * scale).round() as u32)
}

pub(super) fn points(text: &str) -> Option<u32> {
    scaled(
        text.strip_suffix("pt").unwrap_or(text),
        12_700.,
        f64::from(u32::MAX) / 12_700.,
    )
}
pub(super) fn percent(text: &str) -> Option<u32> {
    scaled(text.strip_suffix('%').unwrap_or(text), 1000., 100.)
}

pub(super) fn rgba(text: &str) -> Option<(&str, u32)> {
    let hex = text.trim().trim_start_matches('#');
    if hex.len() != 8 || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    let a = u8::from_str_radix(&hex[6..], 16).ok()?;
    Some((&hex[..6], u32::from(a) * 100_000 / 255))
}

/// Whether a stop of a gradient or a color of a pattern has an opacity,
/// which the opaque colors of those paints cannot hold.
#[cfg(feature = "pptx")]
pub(super) fn alpha_stop(text: &str) -> bool {
    text.split([';', ',', '-', ':', '@'])
        .any(|part| rgba(part).is_some_and(|(_, alpha)| alpha != 100_000))
}

/// An opaque color of a presentation, where eight digits are `RRGGBBAA`.
pub(super) fn opaque(text: &str) -> Option<Color> {
    match rgba(text) {
        Some((rgb, 100_000)) => color(rgb),
        Some(_) => None,
        None => color(text),
    }
}

pub(super) fn gradient(text: &str, presentation: bool) -> Option<LinearGradient> {
    let mut parts = text
        .split([';', ',', '-'])
        .map(str::trim)
        .take(259)
        .collect::<Vec<_>>();
    let linear = parts[0].eq_ignore_ascii_case("linear");
    if linear {
        parts.remove(0);
    }
    let mut angle = 0;
    if parts.len() >= 3 {
        let last = parts[parts.len() - 1];
        let degrees = last
            .strip_prefix("angle=")
            .unwrap_or(last)
            .trim_end_matches("deg");
        if linear
            || last.starts_with("angle=")
            || (last.len() < 3 && degrees.parse::<u16>().is_ok())
        {
            angle = degrees.parse::<u16>().ok()? % 360;
            parts.pop();
        }
    }
    if !(2..=256).contains(&parts.len()) {
        return None;
    }
    let mut colors = Vec::with_capacity(parts.len());
    let mut positions = Vec::new();
    for stop in parts {
        let name = if let Some((c, pos)) = stop.split_once('@') {
            positions.push(percent(pos)?);
            c
        } else {
            stop
        };
        // Presentations use trailing alpha, which a bare DrawingML ARGB
        // stop could silently reinterpret. Sheets accept opaque ARGB.
        colors.push(if presentation {
            opaque(name)?
        } else {
            color(name)?
        });
    }
    if !positions.is_empty() && positions.len() != colors.len() {
        return None;
    }
    if positions
        .iter()
        .enumerate()
        .all(|(i, &p)| p as usize == i * 100_000 / (colors.len() - 1))
    {
        positions.clear();
    }
    Some((colors, positions, angle))
}

pub(super) fn shadow(text: &str, glow: bool) -> Option<Shadow> {
    let mut fields = text.split('-');
    let raw = fields.next()?;
    let default = if glow { "4472C4" } else { "000000" };
    let name = if raw.eq_ignore_ascii_case("true") {
        default
    } else {
        raw.trim_start_matches('#')
    };
    let (name, alpha) = if name.len() == 8 && name.bytes().all(|b| b.is_ascii_hexdigit()) {
        (
            &name[..6],
            Some((u32::from_str_radix(&name[6..], 16).ok()? * 100_000 + 127) / 255),
        )
    } else {
        (name, None)
    };
    let c = color(name)?;
    let radius = points(fields.next().unwrap_or(if glow { "8" } else { "4" }))?;
    let (angle, dist) = if glow {
        (0, 0)
    } else {
        (
            scaled(fields.next().unwrap_or("45"), 60_000., 359.99999)?,
            points(fields.next().unwrap_or("3"))?,
        )
    };
    let opacity = match fields.next() {
        Some(n) => percent(n)?,
        None => alpha.unwrap_or(if glow { 75_000 } else { 40_000 }),
    };
    fields
        .next()
        .is_none()
        .then_some((c, radius, dist, angle, opacity))
}

pub(super) fn pt(n: u32) -> String {
    decimal(f64::from(n) / 12_700., 5)
}
fn pct(n: u32) -> String {
    decimal(f64::from(n) / 1000., 3)
}
pub(super) fn gradient_text(
    (colors, positions, angle): &LinearGradient,
    line: bool,
) -> Option<String> {
    let mut s = String::new();
    if line || !positions.is_empty() {
        for (i, c) in colors.iter().enumerate() {
            let pos = positions
                .get(i)
                .copied()
                .unwrap_or((i * 100_000 / (colors.len() - 1)) as u32);
            write!(
                s,
                "{}@{},",
                color_name(*c).trim_start_matches('#'),
                pct(pos)
            )
            .ok()?;
        }
        write!(s, "angle={angle}deg").ok()?;
    } else {
        s.push_str("linear;");
        for c in colors {
            s.push_str(color_name(*c).trim_start_matches('#'));
            s.push(';');
        }
        s.push_str(&angle.to_string());
    }
    Some(s)
}

pub(super) fn glow_text((c, r, n): (Color, u32, u32)) -> Option<String> {
    let mut s = color_name(c);
    if matches!(c, Color::Rgb(_)) {
        write!(s, "{:02X}", (n * 255 + 50_000) / 100_000).ok()?;
    }
    Some(format!("{s}-{}-{}", pt(r), pct(n)))
}
pub(super) fn shadow_text((c, b, d, a, n): Shadow) -> String {
    let mut text = color_name(c);
    text.reserve(32);
    for (v, unit, digits) in [
        (b, 12_700, 5),
        (a, 60_000, 5),
        (d, 12_700, 5),
        (n, 1_000, 3),
    ] {
        if v.is_multiple_of(unit) {
            let _ = write!(text, "-{}", v / unit);
        } else {
            text.push('-');
            text.push_str(&decimal(f64::from(v) / f64::from(unit), digits));
        }
    }
    text
}

// Compound paints can encode one alpha but no other color transforms.
pub(super) fn project(value: &litchi_drawingml::color::Value) -> Option<(Color, Option<u32>)> {
    use litchi_drawingml::color::{Base, Rgb, Transform, Value};
    let preset = |name: &str| {
        let v = crate::value::Rgba::preset(name)?;
        Some(Color::Rgb(Rgb::new(v.red(), v.green(), v.blue())))
    };
    let mut alpha = None;
    let color = match value {
        Value::Rgb(v) => Color::Rgb(*v),
        Value::Scheme(v) => Color::Scheme(*v),
        Value::System(v) => Color::Rgb(v.last_rgb()?),
        Value::Preset(v) => preset(v.token())?,
        Value::Transformed(t) => {
            if let [Transform::Alpha(a)] = t.transforms() {
                alpha = Some(a.value());
            } else if !t.transforms().is_empty() {
                return None;
            }
            match t.base() {
                Base::Rgb(v) => Color::Rgb(*v),
                Base::Scheme(v) => Color::Scheme(*v),
                Base::System(v) => Color::Rgb(v.last_rgb()?),
                Base::Preset(v) => preset(v.token())?,
                _ => return None,
            }
        },
        _ => return None,
    };
    Some((color, alpha))
}
