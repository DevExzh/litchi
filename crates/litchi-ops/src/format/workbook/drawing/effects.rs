//! Worksheet drawing effects use the same value grammar as slide shapes.
use super::{PictureKey, ShapeKey};
use crate::Props;
use crate::format::paint;
use crate::{Code, Error, Result, node::Value};
use litchi_core::FileFormat;
#[cfg(not(feature = "xlsx"))]
use litchi_xlsb::drawing::edit::{Effects, PictureFormat};
#[cfg(feature = "xlsx")]
use litchi_xlsx::drawing::edit::{Effects, PictureFormat};

pub(crate) fn value(fx: &Effects, key: ShapeKey) -> Option<Value<'static>> {
    let text = match key {
        ShapeKey::SoftEdge => format!("{}pt", paint::pt(fx.soft_edge??)),
        ShapeKey::Reflection => {
            return Some(Value::Token(match fx.reflection?? {
                50_000 => "tight",
                75_000 => "half",
                100_000 => "full",
                _ => return None,
            }));
        },
        ShapeKey::Glow => paint::glow_text(fx.glow??)?,
        ShapeKey::Shadow => paint::shadow_text(fx.shadow??),
        ShapeKey::GradientFill => paint::gradient_text(fx.gradient.as_ref()?.as_ref()?, false)?,
        _ => return None,
    };
    Some(Value::Text(text.into()))
}

pub(crate) fn set(
    format: &mut PictureFormat,
    key: &'static str,
    value: Option<&str>,
) -> Result<()> {
    let fx = format
        .effects
        .get_or_insert_with(|| Box::new(Effects::with_projection(paint::project)));
    let text = value.map(str::trim).filter(|s| {
        !s.eq_ignore_ascii_case("none")
            && (key == "gradientFill" || !s.eq_ignore_ascii_case("false"))
    });
    let bad = || {
        Error::new(
            Code::InvalidValue,
            match key {
                "shadow" => "use true, a color, or color-blur-angle-distance-opacity",
                "glow" => "use true, a color, or color-radius-opacity",
                "reflection" => "use tight, half, full or a percentage from 0 to 100",
                "softEdge" => "use a nonnegative radius in points",
                _ => "use 2 to 256 colors and an optional angle, such as FF0000-0000FF:45",
            },
        )
        .with_property_wire(key)
    };
    match key {
        "softEdge" => {
            fx.soft_edge = Some(text.map(|s| paint::points(s).ok_or_else(bad)).transpose()?)
        },
        "reflection" => {
            fx.reflection = Some(match text {
                None => None,
                Some(s) => Some(match s.to_ascii_lowercase().as_str() {
                    "true" | "small" | "tight" => 50_000,
                    "half" => 75_000,
                    "full" => 100_000,
                    _ => {
                        let n = paint::percent(s).ok_or_else(bad)?;
                        if !matches!(n, 50_000 | 75_000 | 100_000) {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "custom reflection lengths are not supported",
                            )
                            .with_property_wire(key));
                        }
                        n
                    },
                }),
            })
        },
        "shadow" | "glow" => {
            let glow = key == "glow";
            let v = text
                .map(|s| {
                    let normalized;
                    let s = if s.contains(':') {
                        normalized = s.replace(':', "-");
                        &normalized
                    } else {
                        s
                    };
                    paint::shadow(s, glow).ok_or_else(bad)
                })
                .transpose()?;
            if glow {
                fx.glow = Some(v.map(|(c, r, _, _, a)| (c, r, a)));
            } else {
                fx.shadow = Some(v);
            }
        },
        "gradientFill" => {
            if text
                .and_then(|s| s.split_once(':'))
                .is_some_and(|(kind, _)| {
                    kind.eq_ignore_ascii_case("radial") || kind.eq_ignore_ascii_case("path")
                })
            {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "only linear shape gradients are supported",
                )
                .with_property_wire(key));
            }
            fx.gradient = Some(match text {
                None => None,
                // Excel also spells a run of evenly spaced stops C1-C2:angle.
                Some(s) if s.contains(':') => {
                    use litchi_drawingml::chart::edit::formatting::Fill;
                    let Some(Fill::Linear(colors, angle)) =
                        crate::format::chart::formatting::fill(s, true)
                    else {
                        return Err(bad());
                    };
                    Some((colors, Vec::new(), angle))
                },
                Some(s) => Some(paint::gradient(s).ok_or_else(bad)?),
            });
        },
        _ => return Err(bad()),
    }
    Ok(())
}

/// Attribute a drawing-level refusal to the effect or link that requested it.
pub(crate) fn refusal_key(operation: &'static str, format: &PictureFormat) -> Option<&'static str> {
    match operation {
        key @ ("shadow" | "softEdge" | "glow" | "reflection" | "gradientFill" | "hyperlink") => {
            Some(key)
        },
        "effects" | "edit_drawing" => format
            .effects
            .as_ref()
            .and_then(|fx| {
                [
                    (fx.shadow.is_some(), "shadow"),
                    (fx.glow.is_some(), "glow"),
                    (fx.reflection.is_some(), "reflection"),
                    (fx.soft_edge.is_some(), "softEdge"),
                    (fx.gradient.is_some(), "gradientFill"),
                ]
                .into_iter()
                .find(|(set, _)| *set)
                .map(|(_, key)| key)
            })
            .or_else(|| format.hyperlink.is_some().then_some("hyperlink")),
        _ => None,
    }
}

fn effect_index(key: &str, picture: bool) -> Option<usize> {
    use crate::registry::Access::SetAndAdd;
    match super::SHAPE_TABLE.lookup(key)?.1.access {
        SetAndAdd(ShapeKey::Glow) => Some(0),
        SetAndAdd(ShapeKey::Shadow) => Some(1),
        SetAndAdd(ShapeKey::Reflection) => Some(2),
        SetAndAdd(ShapeKey::SoftEdge) => Some(3),
        SetAndAdd(ShapeKey::GradientFill) if !picture => Some(4),
        SetAndAdd(ShapeKey::Hyperlink) if !picture => Some(5),
        _ => None,
    }
}

/// Whether effects are written apart from the other properties of a drawing.
#[cfg(feature = "xlsx")]
pub(crate) fn is_effect(key: &str, picture: bool) -> bool {
    effect_index(key, picture).is_some()
}

// Keep the ordinary admission rules for existing drawing properties. An
// effect may be specified more than once only if all assignments agree.
// Warning mode removes all assignments of a conflicting key together.
pub(crate) fn coalesce<'a>(props: &'a Props<'_>, picture: bool) -> Result<Option<Props<'a>>> {
    if props.len() < 2 {
        return Ok(None);
    }
    let mut seen = [None; 6];
    let mut unique = None;
    for (i, (key, value)) in props.iter().enumerate() {
        if let Some(slot) = effect_index(key.as_str(), picture)
            && let Some(previous) = seen[slot].replace(value)
        {
            if previous != value {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "conflicting drawing assignments",
                )
                .with_property_wire(key.as_str()));
            }
            unique.get_or_insert_with(|| {
                let mut prefix = Props::with_capacity(props.len() - 1);
                for (k, v) in props.iter().take(i) {
                    prefix.push(k.reborrow(), v.reborrow());
                }
                prefix
            });
            continue;
        }
        if let Some(filtered) = &mut unique {
            filtered.push(key.reborrow(), value.reborrow());
        }
    }
    Ok(unique)
}

/// Name the replacement fill when its combination with a placement is
/// refused. Appearance and placement still use separate writers.
pub(crate) fn fill_refusal(error: Error, props: &Props<'_>) -> Error {
    match props
        .iter()
        .find(|(k, _)| k.as_str().eq_ignore_ascii_case("fill"))
    {
        Some((key, _))
            if error.code() == Code::InvalidArgument && error.property_wire().is_none() =>
        {
            let refused = Error::new(Code::UnsupportedProperty, error.message().to_owned());
            refused.with_property_wire(key.as_str())
        },
        _ => error,
    }
}

// The registry uses canonical names. Warning-mode retries and diagnostics
// must identify the actual assignment, including the caller's capitalization.
pub(crate) fn spelled(error: Error, props: &Props<'_>) -> Error {
    if let Some(name) = error.property_wire()
        && let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case(name))
    {
        return error.with_property_wire(key.as_str());
    }
    error
}

// Existing click targets are inert, including workbook jumps and schemes
// that cannot be authored. Keep duplicates for the normal admission error.
pub(crate) fn without_unchanged_link<'a>(props: &'a Props<'_>, current: &str) -> Option<Props<'a>> {
    let mut links = props
        .iter()
        .filter(|(key, _)| key.as_str().eq_ignore_ascii_case("hyperlink"));
    if links.next()?.1.as_text()? != current || links.next().is_some() {
        return None;
    }
    let mut remaining = Props::with_capacity(props.len() - 1);
    for (key, value) in props.iter() {
        if !key.as_str().eq_ignore_ascii_case("hyperlink") {
            remaining.push(key.reborrow(), value.reborrow());
        }
    }
    Some(remaining)
}

pub(crate) fn picture_property(
    format: &mut PictureFormat,
    key: PictureKey,
    name: &'static str,
    input: Option<String>,
    file: FileFormat,
) -> Result<()> {
    use litchi_drawingml::lexical::{percentage, percentage_in};

    let error = |code, message: &'static str| Error::new(code, message).with_format(file);
    let invalid =
        |name: &'static str, message| error(Code::InvalidValue, message).with_property_wire(name);
    let raw = input.as_deref().unwrap_or_default();
    let value = raw.trim();
    let bad = || invalid(name, "invalid picture formatting value");
    let edge = |s: &str| {
        let s = s.trim();
        if s.ends_with('%') {
            percentage(s)
        } else {
            percentage(&format!("{s}%"))
        }
        .map_err(|_| bad())
    };
    match key {
        PictureKey::Shadow | PictureKey::Glow | PictureKey::Reflection | PictureKey::SoftEdge => {
            set(format, name, input.as_deref())?;
        },
        PictureKey::Decorative => format.decorative = Some(value == "true"),
        PictureKey::Hyperlink => {
            format.hyperlink = Some(if value.is_empty() || value.eq_ignore_ascii_case("none") {
                None
            } else {
                if crate::format::workbook::links::target(name, value, file)?
                    .0
                    .is_some()
                {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "a drawing hyperlink needs an external target",
                    )
                    .with_property_wire(name));
                }
                if raw
                    .chars()
                    .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                {
                    return Err(invalid(
                        name,
                        "a drawing hyperlink cannot contain control characters",
                    ));
                }
                input
            });
        },
        PictureKey::Opacity => {
            format.opacity = Some(if value.ends_with('%') {
                percentage_in(value, 0, 100_000).map_err(|_| bad())?
            } else {
                let fraction = value
                    .parse::<f64>()
                    .map_err(|_| invalid(name, "the value is not a number"))?;
                if !(0.0..=1.0).contains(&fraction) {
                    return Err(bad());
                }
                (fraction * 100_000.0).round() as i32
            });
        },
        PictureKey::Crop if value.contains('=') => {
            for assignment in value.split(',') {
                let (label, amount) = assignment.split_once('=').ok_or_else(bad)?;
                let index = ["l", "t", "r", "b"]
                    .iter()
                    .position(|key| label.trim().eq_ignore_ascii_case(key))
                    .ok_or_else(bad)?;
                if format.crop[index].replace(edge(amount)?).is_some() {
                    return Err(invalid(name, "a crop edge was assigned more than once"));
                }
            }
        },
        PictureKey::Crop => {
            let mut parts = value.split(',');
            let left = edge(parts.next().ok_or_else(bad)?)?;
            format.crop = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                (None, None, None, None) => [left; 4],
                (Some(h), None, None, None) => {
                    let h = edge(h)?;
                    [h, left, h, left]
                },
                (Some(t), Some(r), Some(b), None) => [left, edge(t)?, edge(r)?, edge(b)?],
                _ => return Err(bad()),
            }
            .map(Some);
        },
        _ => {
            let Some(i) = key.side() else {
                return Err(bad());
            };
            format.crop[i] = Some(edge(value)?);
        },
    }
    Ok(())
}
