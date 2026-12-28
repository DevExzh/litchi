//! WordprocessingML shading shared by cell, paragraph and run assignments.
use super::{color, direct, invalid, unsupported};
use crate::Result;
use crate::value::{Base, Color, ColorContext, Scalar};
use direct::{Shading, ShadingPattern};
use litchi_docx::color::Theme;

fn channel(raw: &str) -> Result<direct::Color> {
    let parsed = Color::parse(raw, ColorContext::Word)
        .map_err(|_| invalid("expected a Word shading color"))?;
    if matches!(parsed.base(), Base::Rgb(rgb) if !rgb.is_opaque()) {
        return Err(unsupported("Word shading cannot store alpha"));
    }
    color(Scalar::Color(parsed))
}

/// A background color preserves the pattern. A compound value replaces it.
pub(super) fn set(slot: &mut Option<Shading>, raw: Option<&str>) -> Result<()> {
    let Some(raw) = raw
        .map(str::trim)
        .filter(|s| !s.eq_ignore_ascii_case("transparent"))
    else {
        *slot = None;
        return Ok(());
    };
    let (colors, tail) = raw.split_at(raw.find(";theme").unwrap_or(raw.len()));
    let (pattern, colors) = match colors.split_once(';') {
        Some((name, stops)) if name.eq_ignore_ascii_case("gradient") => {
            let mut args = stops.split(';');
            channel(args.next().unwrap_or_default())?;
            channel(args.next().unwrap_or_default())?;
            if args.next().is_some_and(|s| {
                let s = s.trim();
                let digits = s.strip_prefix(['-', '+']).unwrap_or(s);
                digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit())
            }) || args.next().is_some()
            {
                return Err(invalid(
                    "expected two gradient colors and an optional angle",
                ));
            }
            return Err(unsupported("Word shading cannot store a gradient"));
        },
        Some((name, rest)) => {
            if let Some(pattern) = ShadingPattern::from_xml(name.trim()) {
                (Some(pattern), rest)
            } else {
                // OfficeCLI treats a color followed by a pattern as a plain fill.
                let (pattern, foreground) = rest.split_once(';').unzip();
                if ShadingPattern::from_xml(pattern.unwrap_or(rest).trim()).is_none() {
                    return Err(invalid("unknown shading pattern"));
                }
                if let Some(value) = foreground.filter(|s| !s.trim().is_empty()) {
                    channel(value)?;
                }
                (Some(ShadingPattern::Clear), name)
            }
        },
        None if tail.starts_with(";themeFill") => (Some(ShadingPattern::Clear), colors),
        None => (None, colors),
    };
    let mut next = match pattern {
        Some(pattern) => Shading::new(pattern),
        None => slot.unwrap_or(Shading::new(ShadingPattern::Clear)),
    };
    let mut fields = colors.split(';').map(str::trim);
    let fill = fields.next().unwrap_or_default();
    if !fill.is_empty() || pattern.is_none() {
        let c = channel(fill)?;
        next.fill = Some(c.value);
        next.theme_fill = c.theme;
        next.theme_fill_tint = None;
        next.theme_fill_shade = None;
    }
    if let Some(value) = fields.next().filter(|s| !s.is_empty()) {
        let c = channel(value)?;
        next.color = Some(c.value);
        next.theme_color = c.theme;
    }
    if fields.next().is_some() {
        return Err(invalid(
            "shading takes a pattern, fill and optional foreground",
        ));
    }
    // A plain fill uses the generic color suffix. In a triplet themeColor
    // belongs to the foreground and themeFill to the background.
    for field in tail.split(';').skip(1) {
        let bad = || invalid("invalid shading theme attribute");
        let (name, value) = field.split_once('=').ok_or_else(bad)?;
        let name = match (pattern, name) {
            (None, "themeColor") => "themeFill",
            (None, "themeTint") => "themeFillTint",
            (None, "themeShade") => "themeFillShade",
            (None, _) => return Err(bad()),
            _ => name,
        };
        let theme = || Theme::parse(value).ok_or_else(bad);
        let byte = || {
            if value.len() == 2 {
                u8::from_str_radix(value, 16).map_err(|_| bad())
            } else {
                Err(bad())
            }
        };
        match name {
            "themeColor" if next.theme_color.is_none() => next.theme_color = Some(theme()?),
            "themeTint" if next.theme_tint.is_none() => next.theme_tint = Some(byte()?),
            "themeShade" if next.theme_shade.is_none() => next.theme_shade = Some(byte()?),
            "themeFill" if next.theme_fill.is_none() => next.theme_fill = Some(theme()?),
            "themeFillTint" if next.theme_fill_tint.is_none() => {
                next.theme_fill_tint = Some(byte()?)
            },
            "themeFillShade" if next.theme_fill_shade.is_none() => {
                next.theme_fill_shade = Some(byte()?)
            },
            _ => return Err(bad()),
        }
    }
    // A theme alone reads with an implicit automatic background.
    if pattern.is_none()
        && next.fill == Some(direct::HexColor::Auto)
        && let Some(old) = *slot
        && old.fill.is_none()
        && old.theme_fill.is_some()
    {
        let mut implicit = old;
        implicit.fill = next.fill;
        if implicit == next {
            return Ok(());
        }
    }
    *slot = Some(next);
    Ok(())
}
