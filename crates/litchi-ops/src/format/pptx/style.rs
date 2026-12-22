//! Shape fill and effect values in the PowerPoint property vocabulary.
use super::spec::ShapeKey as Key;
use super::text::decimal;
use crate::format::chart::formatting::{color, color_name};
use crate::{Code, Error, Result, value::Scalar};
use litchi_drawingml::chart::edit::formatting::Color;
use litchi_pptx::{
    backgrounds::PatternType,
    opened::{LinearGradient, ShapeStyle},
};
use std::fmt::Write as _;

#[derive(Default, Clone)]
pub(super) struct Assignments {
    pub(super) value: ShapeStyle,
    pub(super) bytes: usize,
    assigned: u16,
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid shape fill or effect")
}

fn scaled(text: &str, scale: f64, max: f64) -> Result<u32> {
    let n = text.trim().parse::<f64>().map_err(|_| invalid())?;
    if !(0.0..=max).contains(&n) {
        return Err(invalid());
    }
    Ok((n * scale).round() as u32)
}

fn points(text: &str) -> Result<u32> {
    scaled(text.trim_end_matches("pt"), 12_700., 1584.)
}
fn percent(text: &str) -> Result<u32> {
    scaled(text.trim_end_matches('%'), 1000., 100.)
}

fn gradient(text: &str) -> Result<LinearGradient> {
    if text.starts_with("radial:") || text.starts_with("path:") {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "only linear shape gradients are supported",
        ));
    }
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
            || (last.len() < 4 && degrees.parse::<u16>().is_ok())
        {
            angle = degrees.parse::<u16>().map_err(|_| invalid())? % 360;
            parts.pop();
        }
    }
    if !(2..=256).contains(&parts.len()) {
        return Err(invalid());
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
        colors.push(color(name).ok_or_else(invalid)?);
    }
    if (!positions.is_empty() && positions.len() != colors.len()) || !positions.is_sorted() {
        return Err(invalid());
    }
    if positions
        .iter()
        .enumerate()
        .all(|(i, &p)| p as usize == i * 100_000 / (colors.len() - 1))
    {
        positions.clear();
    }
    Ok((colors, positions, angle))
}

impl Assignments {
    pub(super) fn has(&self, k: Key) -> bool {
        self.assigned & (1 << (k as usize - Key::Opacity as usize)) != 0
    }
    pub(super) fn stage(&mut self, key: Key, v: Option<Scalar<'_>>) -> Result<()> {
        if self.has(key) {
            return Err(invalid());
        }
        self.assigned |= 1 << (key as usize - Key::Opacity as usize);
        let style = &mut self.value;
        if matches!(key, Key::Opacity | Key::LineOpacity) {
            let opacity = match v {
                Some(Scalar::Number(n)) => Some((n * 100_000.).round() as u32),
                None => None,
                _ => return Err(invalid()),
            };
            if key == Key::Opacity {
                style.opacity = Some(opacity);
            } else {
                style.line_opacity = Some(opacity);
            }
            return Ok(());
        }
        let text = match v {
            None => None,
            Some(Scalar::Text(s)) if s.eq_ignore_ascii_case("none") => None,
            Some(Scalar::Text(s)) => Some(s.trim()),
            _ => return Err(invalid()),
        };
        match key {
            Key::Gradient | Key::LineGradient => {
                let g = text.map(gradient).transpose()?;
                self.bytes += text.map_or(0, str::len);
                if key == Key::Gradient {
                    style.gradient = Some(g);
                } else {
                    style.line_gradient = Some(g);
                }
            },
            Key::Pattern => {
                style.pattern = Some(
                    text.map(|s| {
                        let mut p = s.split(':');
                        let preset = PatternType::from_token(p.next()?)?;
                        let fg = color(p.next().unwrap_or("000000"))?;
                        let bg = color(p.next().unwrap_or("FFFFFF"))?;
                        p.next().is_none().then_some((preset, fg, bg))
                    })
                    .map(|p| p.ok_or_else(invalid))
                    .transpose()?,
                )
            },
            Key::Reflection => {
                style.reflection = Some(match text {
                    None => None,
                    Some("tight" | "true") => Some(50_000),
                    Some("half") => Some(75_000),
                    Some("full") => Some(100_000),
                    _ => return Err(invalid()),
                })
            },
            Key::SoftEdge => style.soft_edge = Some(text.map(points).transpose()?),
            Key::Shadow | Key::InnerShadow | Key::Glow => {
                let glow = key == Key::Glow;
                let mut fields = text.unwrap_or("true").split('-');
                let raw = fields.next().ok_or_else(invalid)?;
                let default = if glow { "4472C4" } else { "000000" };
                let name = if raw.eq_ignore_ascii_case("true") {
                    default
                } else {
                    raw.trim_start_matches('#')
                };
                let (name, alpha) = if name.len() == 8
                    && name.bytes().all(|b| b.is_ascii_hexdigit())
                {
                    (
                        &name[..6],
                        Some(
                            (u32::from_str_radix(&name[6..], 16).map_err(|_| invalid())? * 100_000
                                + 127)
                                / 255,
                        ),
                    )
                } else {
                    (name, None)
                };
                let c = color(name).ok_or_else(invalid)?;
                let radius = points(fields.next().unwrap_or(if glow { "8" } else { "4" }))?;
                if glow {
                    let opacity = fields
                        .next()
                        .map(percent)
                        .transpose()?
                        .or(alpha)
                        .unwrap_or(75_000);
                    style.glow = Some(text.map(|_| (c, radius, opacity)));
                } else {
                    let angle = scaled(fields.next().unwrap_or("45"), 60_000., 359.99999)?;
                    let dist = points(fields.next().unwrap_or("3"))?;
                    let opacity = fields
                        .next()
                        .map(percent)
                        .transpose()?
                        .or(alpha)
                        .unwrap_or(40_000);
                    let shadow = Some(text.map(|_| (c, radius, dist, angle, opacity)));
                    if key == Key::Shadow {
                        style.shadow = shadow;
                    } else {
                        style.inner_shadow = shadow;
                    }
                }
                if fields.next().is_some() {
                    return Err(invalid());
                }
            },
            _ => return Err(invalid()),
        }
        Ok(())
    }
}

pub(super) fn value(style: &ShapeStyle, key: Key) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    let pt = |n: u32| decimal(f64::from(n) / 12_700., 5);
    let pct = |n: u32| decimal(f64::from(n) / 1000., 3);
    let text = match key {
        Key::Opacity => return Value::number(f64::from(style.opacity??) / 100_000.),
        Key::LineOpacity => return Value::number(f64::from(style.line_opacity??) / 100_000.),
        Key::Gradient | Key::LineGradient => {
            let line = key == Key::LineGradient;
            let (colors, positions, angle) = if line {
                &style.line_gradient
            } else {
                &style.gradient
            }
            .as_ref()?
            .as_ref()?;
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
            s
        },
        Key::Pattern => {
            let (kind, fg, bg) = style.pattern??;
            format!("{}:{}:{}", kind.token(), color_name(fg), color_name(bg))
        },
        Key::SoftEdge => format!("{}pt", pt(style.soft_edge??)),
        Key::Reflection => {
            return Some(Value::Token(match style.reflection?? {
                0..70_000 => "tight",
                70_000..95_000 => "half",
                _ => "full",
            }));
        },
        Key::Glow => {
            let (c, r, n) = style.glow??;
            let mut s = color_name(c);
            if matches!(c, Color::Rgb(_)) {
                write!(s, "{:02X}", (n * 255 + 50_000) / 100_000).ok()?;
            }
            format!("{s}-{}-{}", pt(r), pct(n))
        },
        Key::Shadow | Key::InnerShadow => {
            let (c, b, d, a, n) = if key == Key::Shadow {
                style.shadow
            } else {
                style.inner_shadow
            }??;
            format!(
                "{}-{}-{}-{}-{}",
                color_name(c),
                pt(b),
                decimal(f64::from(a) / 60_000., 5),
                pt(d),
                pct(n)
            )
        },
        _ => return None,
    };
    Some(Value::Text(text.into()))
}
