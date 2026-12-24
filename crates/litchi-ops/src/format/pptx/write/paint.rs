//! Preserve a directly reported rich paint when the flat-color writer is reapplied.
use super::*;
use crate::value::{Base, Color, ColorContext};
use litchi_pptx::opened::CellFill;

fn radial(text: &str) -> bool {
    ["radial:", "path:"].iter().any(|kind| {
        text.get(..kind.len())
            .is_some_and(|s| s.eq_ignore_ascii_case(kind))
    })
}

/// Whether a fill names several colors, even if the writer refuses them.
pub(super) fn is_gradient(text: &str) -> bool {
    use super::super::style;
    let text = text.trim();
    text.contains(['-', ';', ','])
        && Color::parse(text, ColorContext::Drawing).is_err()
        && (radial(text) || style::gradient(text).is_some() || style::alpha_stop(text))
}

/// A cell gradient `C1-C2[-ANGLE]`. `None` means `value` is no gradient.
pub(in crate::format::pptx) fn cell_gradient(
    value: &crate::PropValue<'_>,
) -> Option<Result<CellFill>> {
    let text = value.as_text()?.trim();
    if !is_gradient(text) {
        return None;
    }
    if let Some((colors, positions, angle)) = super::super::style::gradient(text)
        && let ([a, b], []) = (colors.as_slice(), positions.as_slice())
    {
        return Some(Ok(CellFill::Linear([*a, *b], angle)));
    }
    Some(Err(error(
        Code::UnsupportedProperty,
        "a cell gradient is linear with two opaque endpoint colors",
    )))
}

/// Whether the alpha of `paint` (a color, optionally with the outline's
/// `:WIDTH:DASH`) differs from a valid `opacity`. The complete color is
/// kept, so that warning mode only drops the opacity.
pub(super) fn contradicts(paint: &crate::PropValue<'_>, opacity: &crate::PropValue<'_>) -> bool {
    let alpha = match paint {
        crate::PropValue::Color(color) => match color.base() {
            Base::Rgb(rgb) => rgb.alpha(),
            _ => 255,
        },
        _ => paint.as_text().map_or(255, |text| {
            crate::format::paint::alpha(text.split(':').next().unwrap_or_default())
        }),
    };
    // Reads report the opacity in thousandths of a percent.
    alpha != 255
        && opacity
            .with_coerced(crate::value::ValueType::Number, |value| {
                Ok(matches!(value, Some(Scalar::Number(n))
                    if (0.0..=1.0).contains(&n) && (n * 255. - f64::from(alpha)).abs() > 0.501))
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
