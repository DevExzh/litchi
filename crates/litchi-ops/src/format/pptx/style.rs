//! Shape fill and effect values in the PowerPoint property vocabulary.
use super::spec::ShapeKey as Key;
use crate::format::chart::formatting::color_name;
pub(super) use crate::format::paint::alpha_stop;
pub(super) use crate::format::paint::gradient;
use crate::format::paint::{self, points, shadow};
use crate::{Code, Error, Result, value::Scalar};
use litchi_pptx::{backgrounds::PatternType, opened::ShapeStyle};

#[derive(Default, Clone)]
pub(super) struct Assignments {
    pub(super) value: ShapeStyle,
    pub(super) bytes: usize,
    assigned: u16,
}

fn invalid(key: Key) -> Error {
    let message = match key {
        Key::Opacity | Key::LineOpacity => {
            "use an opacity from 0 to 1 with a colored fill or outline"
        },
        Key::Gradient | Key::LineGradient => {
            "use 2 to 256 colors such as FF0000-0000FF-45 or color@percent stops and angle=Ndeg"
        },
        Key::Pattern => "use a DrawingML preset or preset:foreground:background",
        Key::Reflection => "use true, tight, half, full or none for reflection",
        Key::SoftEdge => "use a nonnegative soft edge radius in points",
        Key::Glow => "use true, a color or color-radiusPt-opacityPct",
        _ => "use true, a color or color-blurPt-angleDeg-distancePt-opacityPct",
    };
    Error::new(Code::InvalidValue, message)
}

impl Assignments {
    pub(super) fn has(&self, k: Key) -> bool {
        self.assigned & (1 << (k as usize - Key::Opacity as usize)) != 0
    }
    pub(super) fn stage(&mut self, key: Key, v: Option<Scalar<'_>>) -> Result<()> {
        if matches!(key, Key::Gradient | Key::LineGradient)
            && matches!(v,Some(Scalar::Text(s)) if s.starts_with("radial:")||s.starts_with("path:"))
        {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "only linear shape gradients are supported",
            ));
        }
        self.parse(key, v).ok_or_else(|| {
            let paint = matches!(key, Key::Gradient | Key::LineGradient | Key::Pattern);
            if paint && matches!(v, Some(Scalar::Text(s)) if alpha_stop(s)) {
                Error::new(
                    Code::UnsupportedProperty,
                    "gradients and patterns take opaque colors",
                )
                .with_suggestion("use opaque colors and set opacity for the whole paint")
            } else {
                invalid(key)
            }
        })
    }

    fn parse(&mut self, key: Key, v: Option<Scalar<'_>>) -> Option<()> {
        if self.has(key) {
            return None;
        }
        self.assigned |= 1 << (key as usize - Key::Opacity as usize);
        let style = &mut self.value;
        if matches!(key, Key::Opacity | Key::LineOpacity) {
            let opacity = match v {
                Some(Scalar::Number(n)) => Some((n * 100_000.).round() as u32),
                None => None,
                _ => return None,
            };
            if key == Key::Opacity {
                style.opacity = Some(opacity);
            } else {
                style.line_opacity = Some(opacity);
            }
            return Some(());
        }
        let text = match v {
            None => None,
            Some(Scalar::Text(s)) if s.eq_ignore_ascii_case("none") => None,
            Some(Scalar::Text(s)) => Some(s.trim()),
            _ => return None,
        };
        match key {
            Key::Gradient | Key::LineGradient => {
                let g = match text {
                    Some(t) => Some(gradient(t, true)?),
                    None => None,
                };
                self.bytes += text.map_or(0, str::len);
                if key == Key::Gradient {
                    style.gradient = Some(g);
                } else {
                    style.line_gradient = Some(g);
                }
            },
            Key::Pattern => {
                style.pattern = Some(if let Some(s) = text {
                    let mut p = s.split(':');
                    let kind = PatternType::from_token(p.next()?)?;
                    let fg = paint::opaque(p.next().unwrap_or("000000"))?;
                    let bg = paint::opaque(p.next().unwrap_or("FFFFFF"))?;
                    if p.next().is_some() {
                        return None;
                    }
                    Some((kind, fg, bg))
                } else {
                    None
                });
            },
            Key::Reflection => {
                style.reflection = Some(match text {
                    None => None,
                    Some("tight" | "true") => Some(50_000),
                    Some("half") => Some(75_000),
                    Some("full") => Some(100_000),
                    _ => return None,
                })
            },
            Key::SoftEdge => {
                style.soft_edge = Some(if let Some(v) = text {
                    Some(points(v)?)
                } else {
                    None
                })
            },
            Key::Shadow | Key::InnerShadow | Key::Glow => {
                let glow = key == Key::Glow;
                let (c, radius, dist, angle, opacity) = shadow(text.unwrap_or("true"), glow)?;
                if glow {
                    style.glow = Some(text.map(|_| (c, radius, opacity)));
                } else {
                    let shadow = Some(text.map(|_| (c, radius, dist, angle, opacity)));
                    if key == Key::Shadow {
                        style.shadow = shadow;
                    } else {
                        style.inner_shadow = shadow;
                    }
                }
            },
            _ => return None,
        }
        Some(())
    }
}

pub(super) fn value(style: &ShapeStyle, key: Key) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    let text = match key {
        Key::Opacity => return Value::number(f64::from(style.opacity??) / 100_000.),
        Key::LineOpacity => return Value::number(f64::from(style.line_opacity??) / 100_000.),
        Key::Gradient | Key::LineGradient => {
            let line = key == Key::LineGradient;
            let gradient = if line {
                &style.line_gradient
            } else {
                &style.gradient
            }
            .as_ref()?
            .as_ref()?;
            paint::gradient_text(gradient, line)?
        },
        Key::Pattern => {
            let (kind, fg, bg) = style.pattern??;
            format!("{}:{}:{}", kind.token(), color_name(fg), color_name(bg))
        },
        Key::SoftEdge => format!("{}pt", paint::pt(style.soft_edge??)),
        Key::Reflection => {
            return Some(Value::Token(match style.reflection?? {
                0..70_000 => "tight",
                70_000..95_000 => "half",
                _ => "full",
            }));
        },
        Key::Glow => paint::glow_text(style.glow??)?,
        Key::Shadow => paint::shadow_text(style.shadow??),
        Key::InnerShadow => paint::shadow_text(style.inner_shadow??),
        _ => return None,
    };
    Some(Value::Text(text.into()))
}
