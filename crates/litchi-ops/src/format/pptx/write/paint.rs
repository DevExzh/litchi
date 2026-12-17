//! Preserve a directly reported rich paint when the flat-color writer is reapplied.
use super::*;
use crate::value::{Base, Color, ColorContext};

fn paint_color(key: &str, value: &crate::PropValue<'_>) -> Option<Color> {
    if !["line", "highlight", "color", "fill"]
        .iter()
        .any(|k| key.eq_ignore_ascii_case(k))
    {
        return None;
    }
    let color = match value {
        crate::PropValue::Color(c) => *c,
        crate::PropValue::Text(s) => Color::parse(s, ColorContext::Drawing).ok()?,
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
