//! OfficeCLI table dimensions and border spellings for OpenDocument writers.

use crate::value::{Length, LengthContext};

/// Normalize one width or a list of column widths. A bare number has the
/// native document context (twips in a text document).
pub(crate) fn widths(
    input: &str,
    context: LengthContext,
    format: fn(Length) -> String,
) -> Option<String> {
    let mut out = String::new();
    for part in input.split([',', ';']) {
        let raw = part.trim();
        let raw = if context == LengthContext::WordSpacing {
            raw.strip_suffix("dxa").unwrap_or(raw)
        } else {
            raw
        };
        let width = Length::parse_in(raw, context)
            .or_else(|_| Length::parse(raw))
            .ok()?;
        if width.emu() <= 0 {
            return None;
        }
        if !out.is_empty() {
            out.push(',');
        }
        out.push_str(&format(width));
    }
    Some(out)
}

/// Translate OfficeCLI's aliases only. The leaf validates the resulting
/// attribute with the common ODF `BorderSpec` and length codecs.
pub(crate) fn border(input: &str) -> Option<String> {
    let raw = input.trim();
    if raw.eq_ignore_ascii_case("none") {
        return Some("none".to_owned());
    }
    let points;
    let (width, style, color) = if let Some((style, rest)) = raw.split_once(';') {
        let (eighths, color) = rest.split_once(';')?;
        points = format!("{}pt", f64::from(eighths.parse::<u16>().ok()?) / 8.0);
        (points.as_str(), style, color)
    } else {
        let mut words = raw.split_ascii_whitespace();
        let parts = (words.next()?, words.next()?, words.next()?);
        if words.next().is_some() {
            return None;
        }
        parts
    };
    let style = if style == "single" { "solid" } else { style };
    let hex = color.strip_prefix('#').unwrap_or(color);
    Some(format!("{width} {style} #{hex}"))
}
