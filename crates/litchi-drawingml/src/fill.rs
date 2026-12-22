//! `DrawingML` fill primitives.

/// Write a stretch fill covering the complete rectangle.
#[inline]
pub fn write_stretch_rect(xml: &mut String) {
    xml.push_str("<a:stretch><a:fillRect/></a:stretch>");
}

use crate::chart::edit::{
    codec::{element, qname},
    formatting::{Color, child},
};
use crate::{Error, Result, lexical::attribute};
use quick_xml::NsReader;

/// Child order of a DrawingML effect list.
pub const EFFECT_ORDER: &str =
    "blur fillOverlay glow innerShdw outerShdw prstShdw reflection softEdge";

fn percent(n: u32, strict: bool) -> String {
    if strict {
        format!("{}%", f64::from(n) / 1000.)
    } else {
        n.to_string()
    }
}

fn color_fields(color: Color) -> (&'static str, String) {
    match color {
        Color::Rgb(v) => ("srgbClr", v.to_string()),
        Color::Scheme(v) => ("schemeClr", v.token().to_owned()),
    }
}

/// Serialize one base color, optionally using paired tags for spreadsheet charts.
pub fn color_xml(a: &[u8], color: Color, paired: bool) -> String {
    let (name, value) = color_fields(color);
    let tag = qname(a, name);
    if paired {
        format!(r#"<{tag} val="{value}"></{tag}>"#)
    } else {
        format!(r#"<{tag} val="{value}"/>"#)
    }
}

/// Serialize a linear gradient. Empty positions distribute stops uniformly.
///
/// # Errors
/// Rejects invalid angles, stop counts or positions outside the gradient.
pub fn linear_xml(
    a: &[u8],
    colors: &[Color],
    positions: &[u32],
    degrees: u16,
    strict: bool,
    paired: bool,
) -> Result<String> {
    if !(2..=256).contains(&colors.len())
        || degrees >= 360
        || (!positions.is_empty() && positions.len() != colors.len())
        || positions.iter().any(|&v| v > 100_000)
    {
        return Err(Error::Invalid("invalid chart gradient".into()));
    }
    let mut stops = String::new();
    for (i, c) in colors.iter().enumerate() {
        let pos = percent(
            positions
                .get(i)
                .copied()
                .unwrap_or((i * 100_000 / (colors.len() - 1)) as u32),
            strict,
        );
        stops.push_str(&element(
            a,
            "gs",
            &format!(r#" pos="{pos}""#),
            &color_xml(a, *c, paired),
        ));
    }
    let mut body = element(a, "gsLst", "", &stops);
    let angle = u32::from(degrees) * 60_000;
    body.push_str(&element(
        a,
        "lin",
        &format!(r#" ang="{angle}" scaled="1""#),
        "",
    ));
    Ok(element(a, "gradFill", "", &body))
}

/// Shadow color, blur and distance in EMU, angle in 60,000ths of a degree
/// and opacity in thousandths of a percent.
pub type Shadow = (Color, u32, u32, u32, u32);

/// Write a shadow or glow color with an explicit opacity.
///
/// # Errors
/// Returns an error for opacity outside zero through 100 percent.
pub fn effect_color(a: &[u8], color: Color, opacity: u32, strict: bool) -> Result<String> {
    if opacity > 100_000 {
        return Err(Error::Invalid("invalid effect opacity".into()));
    }
    let alpha = element(
        a,
        "alpha",
        &format!(r#" val="{}""#, percent(opacity, strict)),
        "",
    );
    let (name, value) = color_fields(color);
    Ok(element(a, name, &format!(r#" val="{value}""#), &alpha))
}

/// Serialize an inner or outer shadow.
///
/// # Errors
/// Returns an error for invalid opacity or direction.
pub fn shadow_xml(
    a: &[u8],
    (color, blur, dist, dir, opacity): Shadow,
    inner: bool,
    strict: bool,
) -> Result<String> {
    if dir >= 21_600_000 {
        return Err(Error::Invalid("invalid shadow angle".into()));
    }
    let (name, rotate) = if inner {
        ("innerShdw", "")
    } else {
        ("outerShdw", r#" rotWithShape="0""#)
    };
    Ok(element(
        a,
        name,
        &format!(r#" blurRad="{blur}" dist="{dist}" dir="{dir}"{rotate}"#),
        &effect_color(a, color, opacity, strict)?,
    ))
}

/// Read a direct RGB or theme color and its optional alpha through the closing
/// parent tag, with empty elements expanded.
pub fn read_color(r: &mut NsReader<&[u8]>) -> Option<(Color, Option<u32>)> {
    let e = child(r, &[b"srgbClr", b"schemeClr"])?;
    let token = attribute(&e, b"val", r.decoder()).ok()??;
    let c = if e.local_name().as_ref() == b"srgbClr" {
        Color::Rgb(crate::color::Rgb::parse(&token).ok()?)
    } else {
        Color::Scheme(crate::color::Scheme::from_token(&token)?)
    };
    let mut alpha = None;
    while let Some(tag) = child(r, &[b"alpha"]) {
        let v = attribute(&tag, b"val", r.decoder()).ok()??;
        alpha = Some(crate::lexical::percentage_in(&v, 0, 100_000).ok()? as u32);
        r.read_to_end(tag.name()).ok()?;
    }
    if child(r, &[b"srgbClr", b"schemeClr"]).is_some() {
        return None;
    }
    Some((c, alpha))
}

/// Read directly authored pattern colors and their shared alpha, with empty elements expanded.
pub fn read_pattern(r: &mut NsReader<&[u8]>) -> Option<(Color, Color, Option<u32>)> {
    child(r, &[b"fgClr"])?;
    let (fg, a) = read_color(r)?;
    child(r, &[b"bgClr"])?;
    let (bg, b) = read_color(r)?;
    Some((fg, bg, a.filter(|_| a == b)))
}

/// Read an explicit alpha from a solid fill with empty elements expanded.
pub fn read_opacity(r: &mut NsReader<&[u8]>) -> Option<u32> {
    child(
        r,
        &[
            b"srgbClr",
            b"schemeClr",
            b"sysClr",
            b"prstClr",
            b"scrgbClr",
            b"hslClr",
        ],
    )?;
    let tag = child(r, &[b"alpha"])?;
    let v = attribute(&tag, b"val", r.decoder()).ok()??;
    Some(crate::lexical::percentage_in(&v, 0, 100_000).ok()? as u32)
}
