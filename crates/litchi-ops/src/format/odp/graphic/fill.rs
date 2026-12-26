//! Shape paints. A gradient direction in PowerPoint runs clockwise
//! from the horizontal. The ODF resource measures it from vertical.
use super::{Attr, Color, ColorContext, GraphicProperties, Value};
use crate::{Code, Error, Result, format::odp::Odp};
use litchi_odf_common::{
    drawing::resources::{
        area::{Angles, Fill, GEOMETRIES, Index},
        gradient::LegacyStyle as Geometry,
        hatch::Style,
        outline::Outline,
    },
    value::RGBColor,
};
use std::borrow::Cow;

pub(in crate::format::odp) fn index(file: &Odp) -> Option<&Index> {
    file.0
        .fills
        .get_or_init(|| {
            let xml = file.styles_xml().ok()??;
            let generator = if file.is_flat() {
                use litchi_odf_common::core::{XmlStreamLimits, metadata::Metadata};
                // Flat metadata lives before the common styles in the same part.
                xml.contains(":generator")
                    .then(|| {
                        Metadata::from_xml(xml, XmlStreamLimits::owner_default_value())
                            .ok()?
                            .generator
                    })
                    .flatten()
            } else {
                file.metadata().ok().flatten().and_then(|m| m.application)
            };
            let angles = if generator.is_some_and(|g| g.contains("PowerPoint")) {
                Angles::PowerPoint
            } else {
                Angles::Degrees
            };
            Outline::scan(xml, Some(angles)).map(Box::new)
        })
        .as_deref()
        .map(|s| &s.fills)
}

static HATCHES: &[(&str, Style, u16, u32)] = &[
    ("horz", Style::Single, 0, 100),
    ("vert", Style::Single, 900, 100),
    ("upDiag", Style::Single, 450, 100),
    ("dnDiag", Style::Single, 1350, 100),
    ("cross", Style::Double, 0, 100),
    ("diagCross", Style::Double, 450, 100),
    ("narHorz", Style::Single, 0, 50),
    ("narVert", Style::Single, 900, 50),
    ("wdUpDiag", Style::Single, 450, 200),
    ("wdDnDiag", Style::Single, 1350, 200),
];

pub(in crate::format::odp) fn read(
    file: &Odp,
    style: &GraphicProperties<'_>,
    key: Attr,
    stepped: &mut bool,
) -> Option<Value<'static>> {
    let name = style.get(key)?;
    let mode = style.get(Attr::Fill)?;
    let (fill, steps) = index(file)?.paint(key, &name)?;
    *stepped = steps;
    let text = match fill {
        Fill::Gradient {
            style,
            start,
            end,
            angle,
            border,
            center: [x, y],
        } if mode == "gradient" => {
            use std::fmt::Write as _;
            let degrees = if *style == Geometry::Radial {
                0
            } else {
                direction(*angle)
            };
            let mut s = format!(
                "{};{};{};{}",
                style.as_str(),
                start.to_hex(),
                end.to_hex(),
                f64::from(degrees) / 100.
            );
            if *border != 0 {
                let _ = write!(s, ";border={border}");
            }
            if (*x, *y) != (50, 50) {
                let _ = write!(s, ";cx={x};cy={y}");
            }
            s
        },
        Fill::Hatch {
            style: kind,
            color,
            angle,
            spacing,
        } if mode == "hatch" => {
            let &(name, ..) = HATCHES
                .iter()
                .find(|&&(_, k, a, d)| (*kind, *angle, *spacing) == (k, a, d))?;
            let bg = if matches!(
                style.get(Attr::FillHatchSolid).as_deref(),
                Some("true" | "1")
            ) {
                let raw = style.get(Attr::FillColor)?;
                format!(
                    "#{}",
                    litchi_odf_common::value::parse_color(&raw).ok()?.to_hex()
                )
            } else {
                "none".into()
            };
            format!("{name}:#{}:{bg}", color.to_hex())
        },
        Fill::Image(_) if mode == "bitmap" => return Some(Value::Text(Cow::Borrowed("true"))),
        _ => return None,
    };
    Some(Value::Text(Cow::Owned(text)))
}

fn direction(angle: u16) -> u16 {
    (45000 - angle % 36000) % 36000
}

#[cold]
#[inline(never)]
fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid shape fill")
}

#[inline(never)]
fn color(s: &str) -> Result<RGBColor> {
    let c = Color::parse(s.trim(), ColorContext::Drawing).map_err(|_| invalid())?;
    super::super::write::rgb(c).map_err(|_| {
        Error::new(
            Code::UnsupportedProperty,
            "gradients and patterns take opaque colors",
        )
    })
}

fn angle(s: &str) -> Result<u16> {
    let v = s
        .trim_end_matches("deg")
        .parse::<f64>()
        .map_err(|_| invalid())?;
    let scaled = v * 100.;
    if !(0.0..=360.).contains(&v) || (scaled.round() - scaled).abs() > 1e-7 {
        return Err(invalid());
    }
    Ok(scaled.round() as u16 % 36000)
}

#[inline(never)]
pub(in crate::format::odp) fn gradient(text: &str) -> Result<Fill> {
    #[cold]
    fn unsupported() -> Error {
        Error::new(
            Code::UnsupportedProperty,
            "ODP gradients need two opaque endpoint colors",
        )
    }
    let text = text.strip_prefix("gradient:").unwrap_or(text);
    let (input, default) = if let Some(s) = text.strip_prefix("radial:") {
        (s, Geometry::Radial)
    } else if let Some(s) = text.strip_prefix("path:") {
        (s, Geometry::Rectangular)
    } else {
        (text, Geometry::Linear)
    };
    let mut depth = 0usize;
    let mut parts = input
        .split(|c| {
            if c == '(' {
                depth += 1;
            } else if c == ')' {
                depth = depth.saturating_sub(1);
            }
            depth == 0 && matches!(c, ';' | ',' | '-')
        })
        .map(str::trim);
    let first = parts.next().ok_or_else(invalid)?;
    let kind = GEOMETRIES
        .iter()
        .find(|k| k.as_str().eq_ignore_ascii_case(first));
    let a = if kind.is_some() {
        parts.next().ok_or_else(invalid)?
    } else {
        first
    };
    let style = kind.copied().unwrap_or(default);
    let b = parts.next().ok_or_else(invalid)?;
    #[inline(never)]
    fn endpoint(s: &str, expected: f64) -> Result<RGBColor> {
        if let Some((c, p)) = s.split_once('@') {
            let pos = p
                .trim_end_matches('%')
                .parse::<f64>()
                .map_err(|_| invalid())?;
            if !(0.0..=100.).contains(&pos) {
                return Err(invalid());
            }
            if pos != expected {
                return Err(unsupported());
            }
            color(c)
        } else {
            color(s)
        }
    }
    // DrawingML's radial: and path: start at the focus. ODF's
    // centered gradients start at the edge, including in the long form.
    let (first, last) = (endpoint(a, 0.)?, endpoint(b, 100.)?);
    let (start, end) = if default == Geometry::Linear {
        (first, last)
    } else {
        (last, first)
    };
    let mut fields = [None; 4];
    for (i, s) in parts.enumerate() {
        let (k, v) = match s.split_once('=') {
            Some(("border", v)) => (1, v),
            Some(("cx", v)) => (2, v),
            Some(("cy", v)) => (3, v),
            Some(("angle", v)) => (0, v),
            None if i == 0 && (kind.is_some() || s.len() < 3 && s.parse::<u16>().is_ok()) => (0, s),
            None if i == 0 && s == "center" && style != Geometry::Linear => continue,
            None if i == 0
                && matches!(s, "tl" | "tr" | "bl" | "br")
                && style != Geometry::Linear =>
            {
                fields[2] = Some(if s.ends_with('l') { 0 } else { 100 });
                fields[3] = Some(if s.starts_with('t') { 0 } else { 100 });
                continue;
            },
            _ => {
                return Err(if super::super::slide::other_background(text) {
                    unsupported()
                } else {
                    invalid()
                });
            },
        };
        let n = if k == 0 {
            angle(v).map_err(|e| {
                if v.len() >= 6 && color(v).is_ok() {
                    unsupported()
                } else {
                    e
                }
            })?
        } else {
            v.trim_end_matches('%')
                .parse::<u16>()
                .ok()
                .filter(|n| *n <= 100)
                .ok_or_else(invalid)?
        };
        if fields[k].replace(n).is_some() {
            return Err(invalid());
        }
    }
    let [a, b, x, y] = fields;
    let center = [x.unwrap_or(50) as u8, y.unwrap_or(50) as u8];
    if matches!(style, Geometry::Linear | Geometry::Axial) && center != [50, 50] {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "linear and axial gradients have no movable center",
        ));
    }
    if style == Geometry::Radial && a.unwrap_or(0) != 0 {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "radial gradients have no rotation angle",
        ));
    }
    Ok(Fill::Gradient {
        style,
        start,
        end,
        angle: if style == Geometry::Radial {
            0
        } else {
            direction(a.unwrap_or(0))
        },
        border: b.unwrap_or(0) as u8,
        center,
    })
}

#[inline(never)]
pub(in crate::format::odp) fn pattern(text: &str, out: &mut Vec<(Attr, String)>) -> Result<Fill> {
    let mut parts = text.split(':');
    let name = parts.next().ok_or_else(invalid)?;
    let color_fg = color(parts.next().unwrap_or("000000"))?;
    let bg = parts.next().unwrap_or("FFFFFF");
    if parts.next().is_some() {
        return Err(invalid());
    }
    let Some(&(_, style, angle, spacing)) = HATCHES.iter().find(|p| p.0.eq_ignore_ascii_case(name))
    else {
        #[cfg(feature = "pptx")]
        let recognized = litchi_pptx::backgrounds::PatternType::from_token(name).is_some();
        #[cfg(not(feature = "pptx"))]
        let known = " pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 ltHorz ltVert dkHorz dkVert dashHorz dashVert ltDnDiag ltUpDiag dkDnDiag dkUpDiag dashDnDiag dashUpDiag smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag ";
        #[cfg(not(feature = "pptx"))]
        let recognized = known.split_ascii_whitespace().any(|s| s == name);
        return Err(if recognized {
            Error::new(
                Code::UnsupportedProperty,
                "ODP hatches require a line pattern",
            )
        } else {
            invalid()
        });
    };
    super::assign(
        out,
        Attr::FillHatchSolid,
        if bg == "none" { "false" } else { "true" },
    );
    if bg != "none" {
        out.push((Attr::FillColor, color(bg)?.to_hex_string()));
    }
    Ok(Fill::Hatch {
        style,
        color: color_fg,
        angle,
        spacing,
    })
}

pub(super) fn dump(
    file: &Odp,
    style: &GraphicProperties<'_>,
    props: &mut crate::Props<'static>,
) -> bool {
    use crate::{Key, PropValue};
    let (key, attr) = match style.get(Attr::Fill).as_deref() {
        Some("bitmap") => return true,
        Some("gradient") => ("gradient", Attr::FillGradientName),
        Some("hatch") => ("pattern", Attr::FillHatchName),
        _ => ("fill", Attr::Fill),
    };
    let mut stepped = false;
    let value = if attr == Attr::Fill {
        super::read(style, attr)
    } else {
        read(file, style, attr, &mut stepped)
    };
    if let Some(Value::Text(text)) = value {
        props.push(Key::canonical(key), PropValue::Text(text));
    } else if attr != Attr::Fill {
        return true;
    }
    if let Some(Value::Number(n)) = super::read(style, Attr::Opacity) {
        props.push(Key::canonical("opacity"), PropValue::Number(n));
    }
    stepped
}
