//! Worksheet drawing effects use the same value grammar as slide shapes.
use super::features::ShapeKey;
use crate::format::paint;
use crate::{Code, Error, Result, node::Value};
use litchi_xlsx::drawing::edit::{Element, PictureFormat};

pub(super) fn value(element: &Element, key: ShapeKey) -> Option<Value<'static>> {
    let fx = element.effects(paint::project)?;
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

pub(super) fn set(
    format: &mut PictureFormat,
    key: &'static str,
    value: Option<&str>,
) -> Result<()> {
    let fx = format.effects.get_or_insert_with(|| {
        Box::new(litchi_xlsx::drawing::edit::Effects::with_projection(
            paint::project,
        ))
    });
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
                Some(s) => Some(paint::gradient(s, false).ok_or_else(bad)?),
            });
        },
        _ => return Err(bad()),
    }
    Ok(())
}
