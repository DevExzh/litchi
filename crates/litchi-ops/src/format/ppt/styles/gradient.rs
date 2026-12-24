//! Linear OfficeArt shades in the same notation as presentation shape gradients.
use super::{Change, Code, Error, Result, invalid, paint};
use litchi_ppt::odraw::prop::{
    ColorRef,
    gradient::{MAX_STOPS, Position, Stop},
};
use litchi_ppt::slide_order::LinearGradient;
use std::fmt::Write as _;

fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "PPT gradients require ordered RGB stops and a whole-degree linear angle",
    )
}

pub(super) fn parse(text: &str) -> Result<Change> {
    if text.split_once(':').is_some_and(|(kind, _)| {
        ["radial", "path", "rect", "circle", "shape"]
            .iter()
            .any(|s| kind.eq_ignore_ascii_case(s))
    }) {
        return Err(unsupported());
    }
    let mut parts = text
        .split([';', ',', '-'])
        .map(str::trim)
        .take(MAX_STOPS + 3)
        .collect::<Vec<_>>();
    let linear = parts[0].eq_ignore_ascii_case("linear");
    if linear {
        parts.remove(0);
    }
    let last = parts.last().copied().ok_or_else(unsupported)?;
    let angle = if linear
        || last.starts_with("angle=")
        || (parts.len() > 2 && last.len() < 3 && last.parse::<u16>().is_ok())
    {
        parts.pop();
        last.strip_prefix("angle=")
            .unwrap_or(last)
            .trim_end_matches("deg")
            .parse::<u16>()
            .map_err(|_| unsupported())?
            % 360
    } else {
        0
    };
    let count = parts.len();
    if !linear && count > 2 && last.len() == 3 && last.bytes().all(|b| b.is_ascii_digit()) {
        return Err(unsupported());
    }
    if count < 2 {
        return Err(invalid());
    }
    if count > MAX_STOPS {
        return Err(unsupported());
    }
    let positioned = parts[0].contains('@');
    let mut stops = Vec::with_capacity(count);
    let mut previous = -1;
    let mut end_colors = [[0; 3]; 2];
    for (i, part) in parts.into_iter().enumerate() {
        let (name, raw) = if let Some((color, pos)) = part.split_once('@') {
            let pct = pos
                .strip_suffix('%')
                .unwrap_or(pos)
                .parse::<f64>()
                .map_err(|_| invalid())?;
            if !positioned || !(0.0..=100.0).contains(&pct) {
                return Err(invalid());
            }
            (color, (pct * 65536. / 100.).round() as i32)
        } else {
            if positioned {
                return Err(invalid());
            }
            (part, even(i, count))
        };
        if raw <= previous {
            return Err(invalid());
        }
        if (i == 0 && raw != 0) || (i == count - 1 && raw != 65536) {
            return Err(unsupported());
        }
        previous = raw;
        let [r, g, b] = paint(name)
            .map_err(|_| {
                if super::Color::parse(name, super::ColorContext::Drawing).is_ok() {
                    unsupported()
                } else {
                    invalid()
                }
            })?
            .ok_or_else(unsupported)?;
        if count == 2 {
            end_colors[i] = [r, g, b];
        }
        stops.push(Stop::new(
            ColorRef::from_raw(u32::from_le_bytes([r, g, b, 0])),
            Position::new(raw).ok_or_else(unsupported)?,
        ));
    }
    Ok(if count == 2 {
        Change::Gradient(LinearGradient {
            colors: end_colors,
            angle,
        })
    } else {
        Change::GradientStops {
            stops: stops.into(),
            angle,
        }
    })
}

fn even(i: usize, count: usize) -> i32 {
    ((i * 65536 + (count - 1) / 2) / (count - 1)) as i32
}

pub(super) fn format(change: &Change) -> Option<String> {
    match change {
        Change::Gradient(LinearGradient {
            colors: [[r, g, b], [x, y, z]],
            angle,
        }) => Some(format!(
            "linear;{r:02X}{g:02X}{b:02X};{x:02X}{y:02X}{z:02X};{angle}"
        )),
        Change::GradientStops { stops, angle } => {
            let regular = stops
                .iter()
                .enumerate()
                .all(|(i, s)| s.position().raw() == even(i, stops.len()));
            let mut s = String::new();
            if regular {
                s.push_str("linear;");
            }
            for stop in stops.iter() {
                let [r, g, b, _] = stop.color().raw().to_le_bytes();
                write!(s, "{r:02X}{g:02X}{b:02X}").ok()?;
                if regular {
                    s.push(';');
                } else {
                    let pct = f64::from(stop.position().raw()) * 100. / 65536.;
                    write!(
                        s,
                        "@{},",
                        crate::format::presentation_values::decimal(pct, 3)
                    )
                    .ok()?;
                }
            }
            if regular {
                write!(s, "{angle}").ok()?;
            } else {
                write!(s, "angle={angle}deg").ok()?;
            }
            Some(s)
        },
        _ => None,
    }
}
