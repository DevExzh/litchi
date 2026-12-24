//! Preserve a directly reported rich paint when the flat-color writer is reapplied.
use super::*;
use crate::value::{Base, Color, ColorContext};

/// Bare eight-digit colors in presentation scripts have the same order as CSS.
pub(super) fn parse(text: &str) -> Option<Color> {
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
