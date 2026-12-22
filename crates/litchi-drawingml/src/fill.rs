//! `DrawingML` fill primitives.

/// Write a stretch fill covering the complete rectangle.
#[inline]
pub fn write_stretch_rect(xml: &mut String) {
    xml.push_str("<a:stretch><a:fillRect/></a:stretch>");
}

use crate::chart::edit::{
    codec::{element, qname},
    formatting::Color,
};
use crate::{Error, Result};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
};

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
        return Err(Error::Invalid("a linear gradient needs 2 to 256 colors, positions from 0 to 100 percent and an angle below 360 degrees".into()));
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

/// Reject properties that carry extra attributes the edit would discard.
pub fn only_attributes(tag: &BytesStart<'_>, names: &[&[u8]]) -> Option<()> {
    for attr in tag.checked_attributes() {
        let attr = attr.ok()?;
        if attr.key.as_namespace_binding().is_none() && !names.contains(&attr.key.as_ref()) {
            return None;
        }
    }
    Some(())
}

// Consume one direct child or the end of its parent. Keep the original
// slice so the color codec sees the entire choice, including transforms.
fn next<'a>(r: &mut NsReader<&'a [u8]>) -> Option<(Option<BytesStart<'a>>, &'a [u8])> {
    loop {
        let input = *r.get_ref();
        match r.read_resolved_event().ok()? {
            (ns, Event::Start(e))
                if litchi_ooxml_common::xml::is_drawingml_name(
                    &ns,
                    e.name(),
                    e.local_name().as_ref(),
                ) =>
            {
                return Some((Some(e), input));
            },
            (_, Event::End(_)) => return Some((None, input)),
            (_, Event::Text(t)) if t.as_ref().trim_ascii().is_empty() => {},
            (_, Event::Comment(_)) => {},
            _ => return None,
        }
    }
}

/// Read the next DrawingML paint child with empty elements expanded.
/// The inner option ends the list. The outer one rejects unexpected markup.
pub fn child<'a>(r: &mut NsReader<&'a [u8]>, name: &[u8]) -> Option<Option<BytesStart<'a>>> {
    let (tag, _) = next(r)?;
    if let Some(e) = &tag {
        if e.local_name().as_ref() != name {
            return None;
        }
        only_attributes(
            e,
            match name {
                b"lin" => &[b"ang", b"scaled"],
                b"gs" => &[b"pos"],
                _ => &[],
            },
        )?;
    }
    Some(tag)
}

/// Consume the closing tag, rejecting any additional paint children.
pub fn end(r: &mut NsReader<&[u8]>) -> Option<()> {
    next(r)?.0.is_none().then_some(())
}

/// Read the only color child of a paint, preserving its transforms.
/// The namespace reader must expand empty elements.
pub fn read_color(r: &mut NsReader<&[u8]>) -> Option<crate::color::Value> {
    let (tag, input) = next(r)?;
    r.read_to_end(tag?.name()).ok()?;
    let fragment = &input[..input.len() - r.get_ref().len()];
    end(r)?;
    crate::color::read(fragment, &Default::default()).ok()
}
