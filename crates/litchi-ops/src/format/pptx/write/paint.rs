//! Preserve a directly reported rich paint when the flat-color writer is reapplied.
use super::*;
use crate::value::{Base, Color, ColorContext};
use litchi_pptx::opened::CellFill;

/// Bare eight-digit colors in presentation scripts have the same order as CSS.
pub(in crate::format::pptx) fn parse(text: &str) -> Option<Color> {
    let text = text.trim();
    if text.len() == 8 && text.bytes().all(|b| b.is_ascii_hexdigit()) {
        Color::parse(&format!("#{text}"), ColorContext::Drawing).ok()
    } else {
        Color::parse(text, ColorContext::Drawing).ok()
    }
}

pub(in crate::format::pptx) fn input(
    ty: crate::value::ValueType,
    value: &crate::PropValue<'_>,
) -> Option<crate::PropValue<'static>> {
    if !matches!(ty, crate::value::ValueType::Color(_)) {
        return None;
    }
    let text = value.as_text()?.trim();
    (text.len() == 8).then(|| parse(text).map(crate::PropValue::Color))?
}

/// A cell gradient `C1-C2[-ANGLE]`. `None` means `text` is no gradient.
pub(super) fn cell_gradient(text: &str) -> Option<Result<CellFill>> {
    use super::super::style;
    let radial = ["radial:", "path:"].iter().any(|kind| {
        text.get(..kind.len())
            .is_some_and(|s| s.eq_ignore_ascii_case(kind))
    });
    match style::gradient(text, true) {
        Some((colors, positions, angle)) => {
            if let ([a, b], []) = (colors.as_slice(), positions.as_slice()) {
                return Some(Ok(CellFill::Linear([*a, *b], angle)));
            }
        },
        None if radial || style::alpha_stop(text) => {},
        None => return None,
    }
    Some(Err(error(
        Code::UnsupportedProperty,
        "a cell gradient is linear with two opaque endpoint colors",
    )))
}

/// Whether a trailing alpha byte in `paint` (a color, optionally with the
/// outline's `:WIDTH:DASH`) differs from a valid `opacity`. The complete color
/// is kept, so that warning mode only drops the opacity.
pub(super) fn contradicts(paint: &crate::PropValue<'_>, opacity: &crate::PropValue<'_>) -> bool {
    let Some((_, alpha)) = paint
        .as_text()
        .and_then(|text| super::super::background::rgba(text.split(':').next()?))
    else {
        return false;
    };
    opacity
        .with_coerced(crate::value::ValueType::Number, |value| {
            Ok(matches!(value, Some(Scalar::Number(n))
                if (0.0..=1.0).contains(&n) && (n * 100_000. - f64::from(alpha)).abs() >= 197.))
        })
        .unwrap_or(false)
}

fn paint_color(key: &str, value: &crate::PropValue<'_>) -> Option<Color> {
    if !["line", "highlight", "color", "fill"]
        .iter()
        .any(|k| key.eq_ignore_ascii_case(k))
    {
        return None;
    }
    let color = match value {
        crate::PropValue::Color(c) => *c,
        crate::PropValue::Text(s) => parse(s)?,
        _ => return None,
    };
    Some(color)
}

fn direct_rgb(color: &Color) -> bool {
    matches!(color.base(),Base::Rgb(rgb) if rgb.alpha()==255) && color.transforms().is_empty()
}

pub(super) fn has_rich_color(props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(k, v)| paint_color(k.as_str(), v).is_some_and(|c| !direct_rgb(&c)))
}

/// Keep equivalent colors expressed through different accepted syntaxes,
/// including the RGB projection of a preset with no direct RGB override.
pub(super) fn equivalent(
    name: &str,
    wanted: &crate::PropValue<'_>,
    current: &crate::node::Value<'_>,
) -> bool {
    let Some(color) = paint_color(name, wanted) else {
        return false;
    };
    match current {
        crate::node::Value::Color(c) => *c == color,
        crate::node::Value::Text(s) => {
            Color::parse(s, ColorContext::Drawing).is_ok_and(|current| current == color)
        },
        _ => false,
    }
}

/// A fast admission hint only. The scoped color projection confirms equality.
pub(super) fn has_preset(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"prstClr").is_some()
}
