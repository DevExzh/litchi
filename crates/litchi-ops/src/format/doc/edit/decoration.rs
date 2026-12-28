//! Binary Word paragraph properties in the DOCX wire vocabulary.

use super::super::{marks, marks_write, spec::PARAGRAPH_PROPS};
use super::{Code, Error, ParagraphValue as V, PropValue, Props, Result, boolean, color, invalid};
use crate::format::word::SHADING_PATTERNS;
use crate::node::Value;
use litchi_doc::parts::pap::{
    Border, BorderStyle as B, ParagraphProperties, Shading, ShadingPattern, TabLeader as L, TabStop,
};
use litchi_doc::parts::tap::{self, BorderType as T};

static STYLES: &[(&str, B, T)] = &[
    ("nil", B::None, T::None),
    ("single", B::Single, T::Single),
    ("thick", B::Thick, T::Thick),
    ("double", B::Double, T::Double),
    ("dotted", B::Dotted, T::Dotted),
    ("dashed", B::Dashed, T::Dashed),
    ("dotDash", B::DotDash, T::DotDash),
    ("dotDotDash", B::DotDotDash, T::DotDotDash),
    ("triple", B::Triple, T::Triple),
    ("thinThickSmallGap", B::ThinThickSmallGap, T::ThinThickSmall),
    ("thickThinSmallGap", B::ThickThinSmallGap, T::ThickThinSmall),
    (
        "thinThickThinSmallGap",
        B::ThinThickThinSmallGap,
        T::ThinThickThinSmall,
    ),
    (
        "thinThickMediumGap",
        B::ThinThickMediumGap,
        T::ThinThickMedium,
    ),
    (
        "thickThinMediumGap",
        B::ThickThinMediumGap,
        T::ThickThinMedium,
    ),
    (
        "thinThickThinMediumGap",
        B::ThinThickThinMediumGap,
        T::ThinThickThinMedium,
    ),
    ("thinThickLargeGap", B::ThinThickLargeGap, T::ThinThickLarge),
    ("thickThinLargeGap", B::ThickThinLargeGap, T::ThickThinLarge),
    (
        "thinThickThinLargeGap",
        B::ThinThickThinLargeGap,
        T::ThinThickThinLarge,
    ),
    ("wave", B::Wave, T::Wave),
    ("doubleWave", B::DoubleWave, T::DoubleWave),
    ("dashSmallGap", B::DashSmallGap, T::DashSmall),
    ("dashDotStroked", B::DashDotStroked, T::DashDotStroked),
    ("threeDEmboss", B::ThreeDEmboss, T::Emboss),
    ("threeDEngrave", B::ThreeDEngrave, T::Engrave),
    ("outset", B::Outset, T::Outset),
    ("inset", B::Inset, T::Inset),
];

pub(in crate::format::doc) fn style_name(style: B) -> Option<&'static str> {
    STYLES
        .iter()
        .find(|(_, line, _)| *line == style)
        .map(|s| s.0)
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

fn border_fields(wire: &str) -> Option<[&str; 4]> {
    let mut fields = [""; 4];
    if wire.contains(';') {
        for (i, token) in wire.split(';').enumerate() {
            *fields.get_mut(i)? = token.trim();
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
                return None;
            }
            fields[i] = token;
        }
    }
    Some(fields)
}

pub(in crate::format::doc) fn border(wire: &str, key: &'static str) -> Result<Border> {
    parse_border(wire, key, false)
}

pub(in crate::format::doc) fn table_style_name(style: T) -> Option<&'static str> {
    STYLES.iter().find(|s| s.2 == style).map(|s| s.0)
}

pub(in crate::format::doc) fn table_border(
    wire: &str,
    key: &'static str,
) -> Result<tap::BorderStyle> {
    let b = parse_border(wire, key, true)?;
    let line = STYLES
        .iter()
        .find(|s| s.1 == b.style)
        .ok_or_else(|| invalid("unknown DOC table line", key))?;
    Ok(tap::BorderStyle {
        border_type: line.2,
        width: b.width,
        spacing: b.spacing,
        color: b.color,
        shadow: b.shadow,
        frame: b.frame,
    })
}

fn parse_border(wire: &str, key: &'static str, table: bool) -> Result<Border> {
    let bad = || invalid("expected STYLE;SIZE;COLOR;SPACE or SIZE STYLE COLOR", key);
    let [name, size, rgb, space] = border_fields(wire).ok_or_else(bad)?;
    let mut art = false;
    let style = match name.to_ascii_lowercase().as_str() {
        "none" => B::None,
        "solid" if table => B::Single,
        "dash" if table => B::Dashed,
        "dot" if table => B::Dotted,
        "thin" => B::Single,
        "medium" => B::Thick,
        "wavy" => B::Wave,
        "wavydouble" | "wavyheavy" => B::DoubleWave,
        "3demboss" => B::ThreeDEmboss,
        "3dengrave" => B::ThreeDEngrave,
        _ => STYLES
            .iter()
            .find(|s| s.0.eq_ignore_ascii_case(name))
            .map(|s| s.1)
            .or_else(|| {
                art = (table || key.starts_with("pgBorders."))
                    && litchi_core::style::border::BORDER_STYLES
                        .binary_search(&name)
                        .is_ok();
                art.then_some(B::Single)
            })
            .ok_or_else(bad)?,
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
    let color = channel(rgb, key)?;
    if (table || art) && !(2..=96).contains(&width) {
        return Err(bad());
    }
    if art {
        return Err(unsupported(
            key,
            if table {
                "DOC table borders cannot use page border art"
            } else {
                "DOC page border art is not writable"
            },
        ));
    }
    Ok(Border {
        style,
        width,
        spacing,
        color,
        shadow: false,
        frame: false,
    })
}

fn channel(s: &str, key: &'static str) -> Result<Option<(u8, u8, u8)>> {
    if s.is_empty() {
        Ok(None)
    } else {
        paragraph_color(&PropValue::from(s), key)
    }
}

#[cold]
fn unsupported(key: &str, message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
        .with_format(litchi_core::FileFormat::Doc)
        .with_property_wire(key)
}

fn paragraph_color(value: &PropValue<'_>, key: &'static str) -> Result<Option<(u8, u8, u8)>> {
    shading_color(value, key).map(|c| c.map(Into::into))
}

pub(super) fn shading_color(value: &PropValue<'_>, key: &str) -> Result<Option<[u8; 3]>> {
    color(value).map_err(|err| {
        let reason = "DOC colors require opaque RGB or auto";
        if err.code() == Code::UnsupportedCapability {
            unsupported(key, reason)
        } else {
            Error::new(Code::InvalidValue, reason)
                .with_format(litchi_core::FileFormat::Doc)
                .with_property_wire(key)
        }
    })
}

fn pattern(token: &str, key: &'static str) -> Result<ShadingPattern> {
    if token == "nil" {
        return Err(unsupported(key, "DOC has no distinct nil shading pattern"));
    }
    SHADING_PATTERNS
        .iter()
        .find(|(_, s)| *s == token)
        .and_then(|&(n, _)| ShadingPattern::from_u8(n as u8))
        .ok_or_else(|| invalid("unknown shading pattern", key))
}

pub(super) fn shade(wire: &str) -> Result<Shading> {
    let mut fields = wire.split(';');
    let first = fields.next().unwrap_or_default();
    let (pattern, fill) = if let Some(fill) = fields.next() {
        (pattern(first, "shd")?, fill)
    } else {
        (ShadingPattern::Auto, first)
    };
    let foreground_color = channel(fields.next().unwrap_or_default(), "shd")?;
    if wire.is_empty() || fields.next().is_some() {
        return Err(invalid("expected a fill or PATTERN;FILL;FOREGROUND", "shd"));
    }
    Ok(Shading {
        pattern,
        background_color: channel(fill, "shd")?,
        foreground_color,
    })
}

/// Line spacing and rule share a single LSPD operand. Resolve the two
/// keys before staging either, in both direct and grouped edits.
pub(in crate::format::doc) fn spacing(layout: &mut Vec<V>, props: &Props<'_>) -> Result<()> {
    use litchi_doc::parts::pap::LineSpacingType as Rule;
    if layout.len() < 2 {
        return Ok(());
    }
    for (before, name) in [(true, "spaceBeforeLines"), (false, "spaceAfterLines")] {
        let Some(lines) = layout.iter().find_map(|v| match *v {
            V::SpaceBeforeLines(n) if before => Some(n),
            V::SpaceAfterLines(n) if !before => Some(n),
            _ => None,
        }) else {
            continue;
        };
        let Some((index, twips)) = layout.iter().enumerate().find_map(|(i, v)| match *v {
            V::SpaceBefore(n) if before => Some((i, n)),
            V::SpaceAfter(n) if !before => Some((i, n)),
            _ => None,
        }) else {
            continue;
        };
        if twips != V::line_space_twips(lines) {
            let points = if before { "spaceBefore" } else { "spaceAfter" };
            let key = props
                .iter()
                .filter(|(k, _)| k.eq_ignore_ascii_case(name) || k.eq_ignore_ascii_case(points))
                .nth(1)
                .map_or(name, |(k, _)| k.as_str());
            return Err(unsupported(
                key,
                "line units conflict with the requested paragraph spacing",
            ));
        }
        layout.remove(index);
    }
    let Some(i) = layout.iter().position(|v| matches!(v, V::LineSpacing(..))) else {
        return Ok(());
    };
    let Some(j) = layout.iter().position(|v| matches!(v, V::LineRule(_))) else {
        return Ok(());
    };
    if let (V::LineSpacing(n, mode), V::LineRule(rule)) = (layout[i], layout[j]) {
        if mode.is_some() != (rule == Rule::Multiple) {
            let key = props
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case("lineRule"))
                .map_or("lineRule", |(k, _)| k.as_str());
            return Err(unsupported(
                key,
                "lineRule conflicts with the units of lineSpacing",
            ));
        }
        layout[i] = V::LineSpacing(n, Some(rule));
        layout.remove(j);
    }
    Ok(())
}

fn property_index(name: &str) -> Option<usize> {
    PARAGRAPH_PROPS
        .iter()
        .position(|p| name.eq_ignore_ascii_case(p.name))
}

pub(super) fn parse(name: &str, value: &PropValue<'_>) -> Result<Option<V>> {
    let Some(index) = property_index(name) else {
        return Ok(None);
    };
    let key = PARAGRAPH_PROPS[index].name;
    let text = || value.as_text().ok_or_else(|| invalid("expected text", key));
    Ok(Some(match index {
        23 => {
            let n = super::super::metadata::defaults::spacing(value, name)?;
            V::LineSpacing(
                n.unsigned_abs(),
                (n > 0).then_some(litchi_doc::parts::pap::LineSpacingType::Multiple),
            )
        },
        67..=72 => {
            let n = marks_write::int(value, name)?;
            if matches!(index, 67 | 68) && i32::try_from(n).is_err() {
                return Err(invalid(
                    "paragraph spacing exceeds the Word integer range",
                    key,
                ));
            }
            let n = i16::try_from(if index == 70 { n.saturating_neg() } else { n })
                .map_err(|_| unsupported(name, "paragraph value exceeds the DOC range"))?;
            if index <= 68 && !(-20..=31680).contains(&n)
                || index == 69 && n < 0
                || index == 70 && n > 0
            {
                return Err(unsupported(name, "paragraph value exceeds the DOC range"));
            }
            match index {
                67 => V::SpaceBeforeLines(n),
                68 => V::SpaceAfterLines(n),
                69 | 70 => V::FirstLineChars(n),
                71 => V::LeftChars(n),
                _ => V::RightChars(n),
            }
        },
        73 | 74 => {
            let crate::value::ValueType::Token(tokens) = PARAGRAPH_PROPS[index].ty else {
                unreachable!()
            };
            let bad = || invalid("unknown DOC paragraph token", key);
            let n = tokens.index(text()?).ok_or_else(bad)?;
            if index == 73 {
                V::TextAlignment((n as u16).try_into().map_err(|_| bad())?)
            } else {
                V::TextboxTightWrap((n as u8).try_into().map_err(|_| bad())?)
            }
        },
        25..=30 | 53..=58 => V::Border(
            (if index < 31 { index - 25 } else { index - 53 }) as u8,
            border(text()?, key)?,
        ),
        31 | 61 => V::Background(paragraph_color(value, key)?),
        32 | 62 => V::Foreground(paragraph_color(value, key)?),
        33 => V::Pattern(
            u8::try_from(marks_write::int(value, key)?)
                .ok()
                .and_then(ShadingPattern::from_u8)
                .ok_or_else(|| invalid("unknown DOC shading code", key))?,
        ),
        59 => V::Shading(shade(text()?)?),
        60 => V::Pattern(pattern(text()?, key)?),
        64 => V::SnapToGrid(boolean(value, key)?),
        65 => V::AdjustRightIndent(boolean(value, key)?),
        _ => return Ok(None),
    }))
}

pub(in crate::format::doc) fn tabs(
    name: &str,
    value: &PropValue<'_>,
    layout: &mut Vec<V>,
) -> Result<()> {
    let bad = || {
        invalid(
            "expected up to 64 DOC tab stops in twips[:kind[:leader]]",
            "tabs",
        )
    };
    if layout.iter().any(|v| matches!(v, V::Tab(_))) {
        return Err(unsupported(name, "conflicting DOC tab assignments"));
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
        if !(-31680..=31680).contains(&position) {
            return Err(invalid(
                "tab position must be between -31680 and 31680 twips",
                "tabs",
            ));
        }
        if kind == "bar" && leader != L::None {
            return Err(unsupported(name, "a bar tab cannot have a leader"));
        }
        if layout[start..]
            .iter()
            .any(|v| matches!(v,V::Tab(Some(t)) if t.position==position))
        {
            return Err(invalid("tab positions must be distinct", "tabs"));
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
        67 => Value::Int(p.space_before_lines?.into()),
        68 => Value::Int(p.space_after_lines?.into()),
        69 => Value::Int(p.indent_first_line_chars.filter(|&v| v >= 0)?.into()),
        70 => Value::Int(-i64::from(p.indent_first_line_chars.filter(|&v| v < 0)?)),
        71 => Value::Int(p.indent_left_chars?.into()),
        72 => Value::Int(p.indent_right_chars?.into()),
        73 | 74 => {
            let crate::value::ValueType::Token(tokens) = PARAGRAPH_PROPS[index].ty else {
                return None;
            };
            Value::Token(
                tokens.values()[if index == 73 {
                    p.font_align? as usize
                } else {
                    p.text_box_tight_wrap? as usize
                }],
            )
        },
        _ => return None,
    })
}

// Use the registry order to distinguish different edges and individual
// shading channels while keeping the spelling supplied by the caller.
pub(in crate::format::doc) fn check_keys(props: &Props<'_>) -> Result<()> {
    if props.len() < 2 {
        return Ok(());
    }
    let mut seen = [None; 23];
    for (key, _) in props.iter() {
        let Some(index) = property_index(key.as_str()) else {
            continue;
        };
        let slots = match index {
            25..=30 => &mut seen[index - 25..=index - 25],
            53..=58 => &mut seen[index - 53..=index - 53],
            31 | 52 | 61 => &mut seen[6..7],
            32 | 62 => &mut seen[7..8],
            33 | 60 => &mut seen[8..9],
            59 => &mut seen[6..9],
            64 | 65 => &mut seen[index - 55..=index - 55],
            23 | 24 => &mut seen[index - 12..=index - 12],
            2 => &mut seen[13..14],
            67 | 68 => &mut seen[index - 46..=index - 46],
            3 => &mut seen[14..15],
            4 | 71 => &mut seen[15..16],
            5 | 72 => &mut seen[16..17],
            6 | 34 | 69 | 70 => &mut seen[17..18],
            73 | 74 => &mut seen[index - 55..=index - 55],
            i if i == PARAGRAPH_PROPS.len() - 1 => &mut seen[20..21],
            _ => continue,
        };
        for slot in slots {
            let name = key.as_str();
            if let Some(first) = slot.replace(name) {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    format!("conflicting DOC assignments to `{first}` and `{name}`"),
                )
                .with_property_wire(name)
                .with_format(litchi_core::FileFormat::Doc));
            }
        }
    }
    Ok(())
}

// A source can already have these borders. Let the native editor test
// equality before rejecting a change that cannot be written as Brc80.
pub(in crate::format::doc) fn border_issue(setting: V) -> Option<(Code, &'static str)> {
    let V::Border(_, line) = setting else {
        return None;
    };
    if line.style != B::None && !(2..=96).contains(&line.width) {
        Some((
            Code::InvalidValue,
            "DOC border width must be 2 to 96 eighths of a point",
        ))
    } else if matches!(line.style, B::Inset | B::Outset) {
        Some((
            Code::UnsupportedProperty,
            "inset and outset have no Word 97 border encoding",
        ))
    } else {
        None
    }
}

/// Whether a setting that keeps a paragraph from being changed applies to the
/// property `name`. An empty `control` applies to all of them.
fn governs(control: &str, name: &str) -> bool {
    const INDENTS: [&str; 4] = ["indent", "firstLineIndent", "hangingIndent", "rightIndent"];
    let names: &[&str] = match control {
        "leftChars" => &INDENTS[..1],
        "firstLineChars" => &INDENTS[1..3],
        "rightChars" => &INDENTS[3..],
        "mirrorIndents" if name.eq_ignore_ascii_case("align") => return true,
        "list numbering" | "mirrorIndents" => &INDENTS,
        "contextualSpacing" => &["spaceBefore", "spaceAfter"],
        "spaceBeforeAuto" | "spaceBeforeLines" => &["spaceBefore"],
        "spaceAfterAuto" | "spaceAfterLines" => &["spaceAfter"],
        "the outline level of the heading style" => &["outlineLvl"],
        _ => return true,
    };
    names.iter().any(|known| known.eq_ignore_ascii_case(name))
}

#[cold]
pub(in crate::format::doc) fn layout_error(
    err: litchi_doc::package::edit::Error,
    props: &Props<'_>,
) -> Error {
    use litchi_doc::body_text::{Error::Refused, Refusal};
    if let litchi_doc::package::edit::Error::Body(Refused(Refusal::ParagraphLayoutConflict {
        control: "a single-level list",
    })) = &err
        && let Some(name) = super::lists::level_key(props)
    {
        return super::run::unsupported(name, "this DOC list has only level zero");
    }
    if let litchi_doc::package::edit::Error::Body(Refused(
        reason @ (Refusal::TrackedText | Refusal::ParagraphLayoutDependency),
    )) = &err
    {
        if let Some(key) = super::lists::key(props) {
            return super::run::unsupported(
                key,
                "DOC list or level is unavailable on this paragraph",
            );
        }
        for (key, _) in props.iter() {
            if matches!(
                property_index(key.as_str()),
                Some(23 | 25..=30 | 32..=33 | 53..=65 | 67..=74)
            ) {
                return Error::new(Code::UnsupportedProperty, reason.to_string())
                    .with_format(litchi_core::FileFormat::Doc)
                    .with_property_wire(key.as_str());
            }
        }
    }
    if let litchi_doc::package::edit::Error::Body(Refused(
        reason @ (Refusal::TrackedText
        | Refusal::ParagraphLayoutDependency
        | Refusal::ParagraphLayoutConflict { .. }),
    )) = &err
    {
        let control = match reason {
            Refusal::ParagraphLayoutConflict { control } => *control,
            _ => "",
        };
        for (key, value) in props.iter() {
            let name = key.as_str();
            if governs(control, name)
                && (name.eq_ignore_ascii_case("tabs")
                    || matches!(super::paragraph_value(name, value), Ok(Some(_))))
            {
                return Error::new(Code::UnsupportedCapability, reason.to_string())
                    .with_format(litchi_core::FileFormat::Doc)
                    .with_property_wire(name);
            }
        }
    }
    let err = Error::from(err);
    if err.code() == Code::InvalidValue {
        for (key, value) in props.iter() {
            if let Ok(Some(setting)) = parse(key.as_str(), value)
                && let Some((code, message)) = border_issue(setting)
            {
                return Error::new(code, message)
                    .with_format(litchi_core::FileFormat::Doc)
                    .with_property_wire(key.as_str());
            }
        }
    }
    err
}
