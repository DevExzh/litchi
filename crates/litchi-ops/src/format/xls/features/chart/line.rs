//! The `color:width:dash` line grammar of the XLSX chart keys.
use super::{fail, invalid, parts, trim};
use crate::value::{Color, ColorContext, Scalar};
use crate::{Code, Error, Result};
use litchi_xls::chart::{LineChange, LineDash, LineStyle};

/// Where a line is, which decides its default width and short dash names.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Place {
    /// Gridlines and axis lines, which also take `true` and `none`.
    Axis,
    /// The border of the chart or its plot area, which also takes `none`.
    Border,
}

/// The first two names are those of borders, and the next eight belong to
/// gridlines and axis lines.
const DASHES: [(&str, LineDash); 17] = [
    ("dash", LineDash::ShortDash),
    ("dashdot", LineDash::ShortDashDot),
    ("solid", LineDash::Solid),
    ("dot", LineDash::Dot),
    ("sysdot", LineDash::Dot),
    ("sysdash", LineDash::ShortDash),
    ("longdash", LineDash::LongDash),
    ("lgdash", LineDash::LongDash),
    ("dash", LineDash::Dash),
    ("dashdot", LineDash::DashDot),
    ("sysdashdot", LineDash::ShortDashDot),
    ("dashdotdot", LineDash::DashDotDot),
    ("sysdashdotdot", LineDash::DashDotDot),
    ("longdashdot", LineDash::LongDashDot),
    ("lgdashdot", LineDash::LongDashDot),
    ("longdashdotdot", LineDash::LongDashDotDot),
    ("lgdashdotdot", LineDash::LongDashDotDot),
];

#[cold]
#[inline(never)]
pub(super) fn opaque() -> Error {
    fail(
        Code::UnsupportedProperty,
        "use an opaque RGB color for the lines of an XLS chart",
    )
}

/// An opaque RGB color of a chart line.
#[inline(never)]
pub(super) fn color(source: &str) -> Result<litchi_xls::Color> {
    let color = Color::parse(source, ColorContext::Drawing).map_err(|_| invalid())?;
    super::super::super::style::rgb(Some(Scalar::Color(color))).ok_or_else(opaque)
}

#[inline(never)]
pub(super) fn parse(source: &str, place: Place) -> Result<LineChange> {
    let source = trim(source).to_ascii_lowercase();
    if place == Place::Axis {
        match source.as_str() {
            "true" | "show" => return Ok(LineChange::Automatic),
            "false" | "none" | "hide" => return Ok(LineChange::None),
            _ => (),
        }
    } else if source == "none" {
        return Ok(LineChange::None);
    }
    let (color_text, width, name) = match *parts(&source, ':').as_slice() {
        [color] => (color, None, "solid"),
        [color, width] => (color, Some(width), "solid"),
        [color, width, dash] => (color, Some(width), dash),
        _ => return Err(invalid()),
    };
    let color = color(color_text)?;
    let width = match width {
        Some(n) => {
            let n = crate::value::parse_number(n.trim_end_matches("pt"));
            let n = n.ok().filter(|n| (0.0..=1584.0).contains(n));
            Some((n.ok_or_else(invalid)? * 12_700.0).round() as u32)
        },
        None => (place == Place::Border).then_some(9525),
    };
    // Gridlines and axis lines take fewer names.
    let (skip, count) = if place == Place::Axis {
        (2, 8)
    } else {
        (0, DASHES.len())
    };
    let mut dashes = DASHES.iter().skip(skip).take(count);
    let dash = dashes.find(|d| d.0 == name).ok_or_else(invalid)?.1;
    Ok(LineChange::Style(LineStyle { color, width, dash }))
}
