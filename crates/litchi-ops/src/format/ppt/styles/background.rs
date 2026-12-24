//! Slide and master background properties share the OfficeArt shape fill codecs.
use super::{Change, Code, Error, Result, bitmap, fixed, gradient, invalid, paint, shadow_percent};
use crate::{
    node::Value,
    value::{Color, ColorContext, Scalar},
};
use litchi_ppt::slide_order::BackgroundEdit;

pub(in crate::format::ppt) fn value(fill: &BackgroundEdit, key: &str) -> Option<Value<'static>> {
    let paint = fill.paint.as_ref()?;
    let text = match key {
        "background.alpha" if !matches!(paint, Change::Fill(None)) => {
            return Some(Value::Int(shadow_percent(fill.opacity?).round() as i64));
        },
        "background.mode" => {
            let tiled = fill.tiled?;
            return Some(Value::Text(if tiled { "tile" } else { "stretch" }.into()));
        },
        "background" => match paint {
            Change::Fill(None) => "none".into(),
            Change::Fill(Some([r, g, b])) => Color::rgb(*r, *g, *b).to_string(),
            Change::Pattern(mask, colors) => format!("pattern:{}", bitmap::format(*mask, *colors)),
            Change::KeepImage => "image".into(),
            _ => gradient::format(paint)?,
        },
        _ => return None,
    };
    Some(Value::Text(text.into()))
}

fn unsupported(message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
}

/// Repeating a value is harmless. Two different values contradict each other.
fn assign_once<T: PartialEq>(slot: &mut Option<T>, value: T) -> Result<()> {
    if slot
        .replace(value)
        .is_some_and(|old| slot.as_ref() != Some(&old))
    {
        return Err(unsupported("the property was assigned different values"));
    }
    Ok(())
}

pub(in crate::format::ppt) fn assign(
    edit: &mut BackgroundEdit,
    name: &str,
    value: Option<Scalar<'_>>,
    limit: usize,
) -> Result<()> {
    match (name, value) {
        ("background.mode", Some(Scalar::Text(mode))) => {
            let tiled = if mode.eq_ignore_ascii_case("stretch") {
                false
            } else if mode.eq_ignore_ascii_case("tile") {
                true
            } else if mode.eq_ignore_ascii_case("center") {
                return Err(unsupported("centered pictures have no PPT background mode"));
            } else {
                return Err(invalid());
            };
            assign_once(&mut edit.tiled, tiled)?;
        },
        ("background.alpha", Some(Scalar::Int(n))) if (0..=100).contains(&n) => {
            assign_once(&mut edit.opacity, fixed(n as f64, 100.)?)?;
        },
        ("background", v) => {
            let s = match v {
                Some(Scalar::Text(s)) => s.trim(),
                None => "none",
                _ => return Err(invalid()),
            };
            let hex = s.strip_prefix('#').unwrap_or(s);
            edit.paint = Some(
                if ["clear", "none", "transparent"]
                    .iter()
                    .any(|v| v.eq_ignore_ascii_case(s))
                {
                    Change::Fill(None)
                } else if s.eq_ignore_ascii_case("image") {
                    Change::KeepImage
                } else if let Some(src) = s
                    .strip_prefix("image:")
                    .or_else(|| s.starts_with("data:").then_some(s))
                {
                    bitmap::image(src, limit)?
                } else if let Some(tile) = s.strip_prefix("pattern:") {
                    bitmap::pattern(tile)?
                } else if hex.len() == 8 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
                    let [r, g, b, a] = u32::from_str_radix(hex, 16)
                        .map_err(|_| invalid())?
                        .to_be_bytes();
                    if edit.opacity.replace(fixed(f64::from(a), 255.)?).is_some() {
                        return Err(invalid());
                    }
                    Change::Fill(Some([r, g, b]))
                } else if let Ok(Some(rgb)) = paint(s) {
                    Change::Fill(Some(rgb))
                } else if Color::parse(s, ColorContext::Drawing).is_ok() {
                    return Err(unsupported(
                        "use an RGB background without color transforms",
                    ));
                } else {
                    shade(s)?
                },
            );
        },
        _ => return Err(invalid()),
    }
    Ok(())
}

pub(in crate::format::ppt) fn failed_key(edit: &BackgroundEdit) -> &'static str {
    if edit.tiled.is_some() {
        "background.mode"
    } else if edit.paint.is_none()
        || matches!(edit.paint, Some(Change::Fill(None))) && edit.opacity.is_some()
    {
        "background.alpha"
    } else {
        "background"
    }
}

fn shade(text: &str) -> Result<Change> {
    let text = text.strip_prefix("gradient:").unwrap_or(text);
    if text.ends_with(";scaled=0") {
        return Err(unsupported("PPT has no independent gradient scaling flag"));
    }
    let normalized;
    let text = if let Some((stops, angle)) = text.rsplit_once('-')
        && stops.contains('-')
        && angle.len() == 3
        && angle.parse::<u16>().is_ok()
    {
        normalized = format!("{stops}-angle={angle}");
        normalized.as_str()
    } else {
        text
    };
    gradient::parse(text)
}
