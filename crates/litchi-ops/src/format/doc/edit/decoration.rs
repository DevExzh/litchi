//! Binary Word paragraph properties in the DOCX wire vocabulary.

use super::super::{marks, marks_write};
use super::{ParagraphValue as V, PropValue, Result, boolean, color, invalid};
use crate::format::word_shading::SHADING_PATTERNS;
use crate::node::Value;
use litchi_doc::parts::pap::{
    Border, BorderStyle as B, ParagraphProperties, Shading, ShadingPattern, TabLeader as L, TabStop,
};

static STYLES: &[(&str, B)] = &[
    ("nil", B::None),
    ("single", B::Single),
    ("thick", B::Thick),
    ("double", B::Double),
    ("dotted", B::Dotted),
    ("dashed", B::Dashed),
    ("dotDash", B::DotDash),
    ("dotDotDash", B::DotDotDash),
    ("triple", B::Triple),
    ("thinThickSmallGap", B::ThinThickSmallGap),
    ("thickThinSmallGap", B::ThickThinSmallGap),
    ("thinThickThinSmallGap", B::ThinThickThinSmallGap),
    ("thinThickMediumGap", B::ThinThickMediumGap),
    ("thickThinMediumGap", B::ThickThinMediumGap),
    ("thinThickThinMediumGap", B::ThinThickThinMediumGap),
    ("thinThickLargeGap", B::ThinThickLargeGap),
    ("thickThinLargeGap", B::ThickThinLargeGap),
    ("thinThickThinLargeGap", B::ThinThickThinLargeGap),
    ("wave", B::Wave),
    ("doubleWave", B::DoubleWave),
    ("dashSmallGap", B::DashSmallGap),
    ("dashDotStroked", B::DashDotStroked),
    ("threeDEmboss", B::ThreeDEmboss),
    ("threeDEngrave", B::ThreeDEngrave),
    ("outset", B::Outset),
    ("inset", B::Inset),
];

pub(in crate::format::doc) fn style_name(style: B) -> Option<&'static str> {
    STYLES.iter().find(|(_, line)| *line == style).map(|s| s.0)
}

fn width(token: &str) -> Option<u8> {
    if let Ok(n) = token.parse() {
        return Some(n);
    }
    let lower = token.to_ascii_lowercase();
    for (unit, factor) in [("pt", 8.0), ("cm", 576.0 / 2.54), ("in", 576.0)] {
        if let Some(n) = lower.strip_suffix(unit) {
            let n = (n.trim().parse::<f64>().ok()? * factor).round();
            return (2.0..=96.0).contains(&n).then_some(n as u8);
        }
    }
    None
}

pub(in crate::format::doc) fn border(wire: &str, key: &'static str) -> Result<Border> {
    let bad = || invalid("expected STYLE;SIZE;COLOR;SPACE or SIZE STYLE COLOR", key);
    let mut fields = [""; 4];
    if wire.contains(';') {
        for (i, token) in wire.split(';').enumerate() {
            *fields.get_mut(i).ok_or_else(bad)? = token.trim();
        }
    } else {
        for token in wire.split_whitespace() {
            let i = if fields[1].is_empty() && width(token).is_some() {
                1
            } else if fields[0].is_empty() {
                0
            } else {
                2
            };
            if !fields[i].is_empty() {
                return Err(bad());
            }
            fields[i] = token;
        }
    }
    let [name, size, rgb, space] = fields;
    let style = match name.to_ascii_lowercase().as_str() {
        "none" => B::None,
        "thin" => B::Single,
        "medium" => B::Thick,
        "wavy" => B::Wave,
        "wavydouble" | "wavyheavy" => B::DoubleWave,
        "3demboss" => B::ThreeDEmboss,
        "3dengrave" => B::ThreeDEngrave,
        _ => {
            STYLES
                .iter()
                .find(|(s, _)| s.eq_ignore_ascii_case(name))
                .ok_or_else(bad)?
                .1
        },
    };
    let width = if size.is_empty() {
        if style == B::Thick { 12 } else { 4 }
    } else {
        width(size).ok_or_else(bad)?
    };
    let spacing = if space.is_empty() {
        0
    } else {
        space.parse().map_err(|_| bad())?
    };
    if spacing > 31 {
        return Err(bad());
    }
    Ok(Border {
        style,
        width,
        spacing,
        color: channel(rgb)?,
        shadow: false,
        frame: false,
    })
}

fn channel(s: &str) -> Result<Option<(u8, u8, u8)>> {
    if s.is_empty() {
        Ok(None)
    } else {
        Ok(color(&PropValue::from(s))?.map(Into::into))
    }
}

fn pattern(token: &str) -> Result<ShadingPattern> {
    SHADING_PATTERNS
        .iter()
        .find(|(_, s)| *s == token)
        .and_then(|&(n, _)| ShadingPattern::from_u8(n as u8))
        .ok_or_else(|| invalid("unknown shading pattern", "shading.val"))
}

fn shade(wire: &str) -> Result<Shading> {
    let mut fields = wire.split(';');
    let first = fields.next().unwrap_or_default();
    let (pattern, fill) = if let Some(fill) = fields.next() {
        (pattern(first)?, fill)
    } else {
        (ShadingPattern::Auto, first)
    };
    let foreground_color = channel(fields.next().unwrap_or_default())?;
    if wire.is_empty() || fields.next().is_some() {
        return Err(invalid("expected a fill or PATTERN;FILL;FOREGROUND", "shd"));
    }
    Ok(Shading {
        pattern,
        background_color: channel(fill)?,
        foreground_color,
    })
}

pub(super) fn parse(name: &str, value: &PropValue<'_>) -> Result<Option<V>> {
    let Some((index, spec)) = super::super::spec::PARAGRAPH_PROPS
        .iter()
        .enumerate()
        .find(|(_, p)| name.eq_ignore_ascii_case(p.name))
    else {
        return Ok(None);
    };
    let key = spec.name;
    let text = || value.as_text().ok_or_else(|| invalid("expected text", key));
    Ok(Some(match index {
        25..=30 | 53..=58 => V::Border(
            (if index < 31 { index - 25 } else { index - 53 }) as u8,
            border(text()?, key)?,
        ),
        31 | 61 => V::Background(color(value)?.map(Into::into)),
        32 | 62 => V::Foreground(color(value)?.map(Into::into)),
        33 => V::Pattern(
            u8::try_from(marks_write::int(value, key)?)
                .ok()
                .and_then(ShadingPattern::from_u8)
                .ok_or_else(|| invalid("unknown DOC shading code", key))?,
        ),
        59 => V::Shading(shade(text()?)?),
        60 => V::Pattern(pattern(text()?)?),
        64 => V::SnapToGrid(boolean(value, key)?),
        65 => V::AdjustRightIndent(boolean(value, key)?),
        _ => return Ok(None),
    }))
}

pub(in crate::format::doc) fn tabs(value: &PropValue<'_>, layout: &mut Vec<V>) -> Result<()> {
    let bad = || {
        invalid(
            "expected up to 64 DOC tab stops in twips[:kind[:leader]]",
            "tabs",
        )
    };
    if layout.iter().any(|v| matches!(v, V::Tab(_))) {
        return Err(bad());
    }
    let start = layout.len();
    let mut add = |s: &str| {
        let mut fields = s.trim().split(':');
        let position = fields.next().ok_or_else(bad)?.parse().map_err(|_| bad())?;
        let kind = fields.next().unwrap_or("start");
        let kind = match kind {
            "start" => "left",
            "end" => "right",
            _ => kind,
        };
        let alignment = marks_write::tab_alignment(kind);
        let token = fields.next().unwrap_or("none");
        let leader = marks_write::tab_leader(token);
        if layout.len() - start >= 64
            || fields.next().is_some()
            || marks::tab_val(alignment) != kind
            || marks::tab_leader(leader) != token
        {
            return Err(bad());
        }
        layout.push(V::Tab(Some(TabStop {
            position,
            alignment,
            leader,
        })));
        Ok(())
    };
    match value {
        PropValue::List(items) => {
            for s in items.iter() {
                add(s)?;
            }
        },
        _ => {
            for s in value.as_text().ok_or_else(bad)?.split(',') {
                add(s)?;
            }
        },
    }
    if layout.len() == start {
        layout.push(V::Tab(None));
    }
    Ok(())
}

pub(in crate::format::doc) fn read(
    p: &ParagraphProperties,
    index: usize,
) -> Option<Value<'static>> {
    Some(match index {
        59 | 60 => {
            let s = p.shading?;
            let name = SHADING_PATTERNS.iter().find(|t| t.0 == s.pattern as i64)?.1;
            if index == 60 {
                return Some(Value::Text(name.into()));
            }
            let hex = |(r, g, b): (u8, u8, u8)| format!("{r:02X}{g:02X}{b:02X}");
            let mut result = format!("{name};{}", s.background_color.map(hex).unwrap_or_default());
            if let Some(rgb) = s.foreground_color {
                result.push(';');
                result.push_str(&hex(rgb));
            }
            Value::Text(result.into())
        },
        61 | 62 => return super::super::parts::paragraph_layout(p, index - 30),
        63 if !p.tab_stops.is_empty() => {
            let mut items = Vec::with_capacity(p.tab_stops.len());
            for tab in &p.tab_stops {
                let kind = marks::tab_val(tab.alignment);
                let mut item = format!("{}:{kind}", tab.position);
                if !matches!(tab.leader, L::None | L::DefaultLeader) {
                    item.push(':');
                    item.push_str(marks::tab_leader(tab.leader));
                }
                items.push(item);
            }
            Value::from(items)
        },
        64 => Value::Bool(p.use_page_setup_settings?),
        65 => Value::Bool(p.adjust_right_indent?),
        _ => return None,
    })
}

// Emit each edge and shading channel once. The numeric pattern also covers
// binary values without a WordprocessingML name. Inset and outset have no
// Word 97 encoding, so replay cannot reproduce them in both border records.
pub(crate) fn omit_from_dump(
    key: &'static str,
    value: &Value<'_>,
    dropped: &mut Vec<&'static str>,
) -> bool {
    if key.starts_with("border.")
        || matches!(
            key,
            "shading" | "shading.foreground" | "shd" | "shading.val" | "fill"
        )
    {
        return true;
    }
    if (key.starts_with("pbdr.")
        && matches!(value, Value::Text(line) if
        line.starts_with("inset;") || line.starts_with("outset;") ||
        !line.split(';').nth(1).and_then(width).is_some_and(|w| (2..=96).contains(&w))))
        || (key == "tabs" && matches!(value, Value::List(stops) if stops.len() > 64))
    {
        dropped.push(key);
        return true;
    }
    false
}
