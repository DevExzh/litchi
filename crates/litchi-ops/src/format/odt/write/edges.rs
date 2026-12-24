//! Word paragraph borders carry their padding in whole points after the colour.
use super::paragraph::matches_any;
use super::{
    Coerced, Length, ParagraphPropertyUpdate, Result, length_text_of, required, text_of, wrong,
};
use crate::node::Value;
use litchi_odf_common::value::{BorderSpec, BorderStyle, ColorOrTransparent};
use litchi_odt::body::{ParagraphProperties, TableProperty as P};

static BORDERS: [P; 4] = [P::BorderTop, P::BorderBottom, P::BorderLeft, P::BorderRight];
static PADDING: [P; 4] = [
    P::PaddingTop,
    P::PaddingBottom,
    P::PaddingLeft,
    P::PaddingRight,
];

pub(in crate::format::odt) fn value(
    p: &ParagraphProperties<'_>,
    index: usize,
) -> Option<Value<'static>> {
    let i = index % 4;
    let padding = p
        .edge(PADDING[i])
        .and_then(|v| Length::parse(v).ok())
        .filter(|n| (0..12_700_000_000).contains(&n.emu()));
    if (32..36).contains(&index) {
        return padding.map(Value::Length);
    }
    let b = p.edge(BORDERS[i])?.parse::<BorderSpec>().ok()?;
    let style = match b.style {
        BorderStyle::None => return Some(Value::Text("none".into())),
        BorderStyle::Solid => "single",
        BorderStyle::Dotted
        | BorderStyle::Dashed
        | BorderStyle::Double
        | BorderStyle::Inset
        | BorderStyle::Outset => b.style.as_str(),
        _ => return None,
    };
    let w = b.width?.physical()?.to_inches().ok()?.value();
    let size = (w * 576.0).round();
    if !(1.0..=65535.0).contains(&size) {
        return None;
    }
    let ColorOrTransparent::Rgb(rgb) = b.color? else {
        return None;
    };
    let mut text = format!(
        "{style};{size};{:02X}{:02X}{:02X}",
        rgb.red(),
        rgb.green(),
        rgb.blue()
    );
    if let Some(n) = padding
        && n.emu() % 12700 == 0
    {
        use std::fmt::Write;
        let _ = write!(text, ";{}", n.emu() / 12700);
    }
    Some(Value::Text(text.into()))
}

#[inline(never)]
pub(super) fn set(
    p: &mut ParagraphPropertyUpdate,
    index: usize,
    key: &'static str,
    v: Option<Coerced>,
) -> Result<()> {
    let i = index % 4;
    let mut put = |side, raw| p.set_edge(side, raw).map_err(|_| wrong(key));
    if (32..36).contains(&index) {
        return put(PADDING[i], length_text_of(v, key)?);
    }
    let text = required(text_of(v, key)?, key)?;
    let mut raw = text.trim();
    if raw.matches(';').count() == 3 {
        let (line, space) = raw.rsplit_once(';').ok_or_else(|| wrong(key))?;
        let n = space
            .trim()
            .parse::<u32>()
            .ok()
            .filter(|n| *n < 1_000_000)
            .ok_or_else(|| wrong(key))?;
        put(PADDING[i], format!("{n}pt"))?;
        raw = line;
    }
    put(BORDERS[i], border(raw, key)?)
}

fn border(raw: &str, key: &'static str) -> Result<String> {
    if matches_any(raw, "none nil") {
        return Ok("none".to_owned());
    }
    let bad = || wrong(key);
    let (kind, width, color) =
        if raw.contains(';') || !raw.as_bytes().iter().any(u8::is_ascii_whitespace) {
            let mut parts = raw.split(';').map(str::trim);
            let triple = (
                parts.next().ok_or_else(bad)?,
                parts.next().unwrap_or(""),
                parts.next().unwrap_or(""),
            );
            if parts.next().is_some() {
                return Err(bad());
            }
            triple
        } else {
            let mut parts = raw.split_ascii_whitespace();
            let width = parts.next().ok_or_else(bad)?;
            let kind = parts.next().ok_or_else(bad)?;
            let color = parts.next().unwrap_or("");
            if parts.next().is_some() {
                return Err(bad());
            }
            (kind, width, color)
        };
    let other = "dotdash dotdotdash triple thinthicksmallgap thickthinsmallgap thinthickthinsmallgap thinthickmediumgap thickthinmediumgap thinthickthinmediumgap thinthicklargegap thickthinlargegap thinthickthinlargegap wave doublewave dashsmallgap dashdotstroked threedemboss threedengrave wavy wavydouble wavyheavy 3demboss 3dengrave";
    let style = if matches_any(kind, "single thin thick medium") {
        "solid"
    } else if matches_any(kind, "double dashed dotted outset inset") {
        kind
    } else if matches_any(kind, other) {
        ""
    } else {
        return Err(bad());
    };
    let size = if width.is_empty() {
        4.0
    } else if let Ok(n) = width.parse::<u16>() {
        f64::from(n)
    } else {
        (litchi_odf_common::value::parse_length(width)
            .map_err(|_| bad())?
            .to_inches()
            .map_err(|_| bad())?
            .value()
            * 576.0)
            .round()
    };
    if !(1.0..=65535.0).contains(&size) {
        return Err(bad());
    }
    let hex = color.strip_prefix('#').unwrap_or(color);
    if color.is_empty() || color.eq_ignore_ascii_case("auto") {
        return Err(super::paragraph::unavailable(key));
    }
    if hex.len() != 6 || !hex.bytes().all(|c| c.is_ascii_hexdigit()) {
        return Err(bad());
    }
    if style.is_empty() {
        return Err(super::paragraph::unavailable(key));
    }
    Ok(format!(
        "{}pt {} #{hex}",
        size / 8.0,
        style.to_ascii_lowercase()
    ))
}

pub(in crate::format::odt) fn conflicting(p: &ParagraphProperties<'_>, index: usize) -> bool {
    let i = index % 4;
    if (32..36).contains(&index) {
        p.conflicting_edge(PADDING[i])
    } else {
        p.conflicting_edge(BORDERS[i]) || p.conflicting_edge(PADDING[i])
    }
}

pub(crate) fn missing_border(
    paragraph: &ParagraphProperties<'_>,
    props: &super::Props<'_>,
) -> Option<&'static str> {
    for (i, side) in BORDERS.iter().enumerate() {
        let name = super::spec::PARAGRAPH_PROPS[28 + i].name;
        if paragraph.edge(*side).is_some() && props.get(crate::Key::wire(name)).is_none() {
            return Some(name);
        }
    }
    None
}
