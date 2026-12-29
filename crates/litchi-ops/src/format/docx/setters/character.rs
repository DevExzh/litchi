//! Character formatting shared by runs, initial paragraph text and styles.

use std::fmt::Write as _;

use litchi_docx::run_effects::EffectKind;

use super::{
    Setter, bool_value, color, direct, int, invalid, parse_border, text, text_effects, token,
};
use crate::format::docx::props::{border_value, shading_fill, shading_pattern};
use crate::node::Value;
use crate::value::{Scalar, Tokens};
use crate::{Props, Result};

pub(crate) static ALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["baseline", "superscript", "subscript"],
    &[("sub", 2), ("super", 1)],
);
pub(crate) use crate::format::word::EMPHASIS;
/// The largest kerning threshold in half-points: [MS-DOC] sprmCHpsKern
/// takes no more, so a larger one cannot be saved as DOC.
pub(crate) const MAX_KERN: i64 = 3276;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Character {
    Font,
    Rtl,
    Vertical,
    Kern,
    Fill,
    Shading,
    Emphasis,
    Border,
    SpecialVanish,
    Grid,
    /// A Word 2010 text effect.
    Effect(EffectKind),
}

impl Character {
    pub(crate) fn read(self, run: &direct::Run) -> Option<Value<'static>> {
        Some(match self {
            Self::Rtl => Value::Bool(run.right_to_left?),
            Self::Vertical => Value::Token(run.vertical_align?.as_str()),
            Self::Kern => Value::Int(run.kerning?.0),
            Self::Fill => shading_fill(run.shading?)?,
            Self::Shading => shading(run.shading?),
            Self::Emphasis => Value::Token(run.emphasis?.as_str()),
            Self::Border => border_value(run.border?),
            Self::SpecialVanish => Value::Bool(run.special_vanish?),
            Self::Grid => Value::Bool(run.snap_to_grid?),
            Self::Effect(kind) => text_effects::read(&run.text_effects, kind)?,
            // The bare font assigns multiple slots. Read the individual slots.
            Self::Font => return None,
        })
    }

    pub(super) fn apply(self, run: &mut direct::Run, value: Option<Scalar<'_>>) -> Result<()> {
        match self {
            Self::Font => {
                Setter::RunFontLatin.apply_run(run, value)?;
                Setter::RunFontEastAsia.apply_run(run, value)?;
                if value.is_some()
                    && let Some(fonts) = &mut run.fonts
                {
                    // A theme slot takes precedence over the literal family.
                    fonts.ascii_theme = None;
                    fonts.h_ansi_theme = None;
                    fonts.east_asia_theme = None;
                }
            },
            Self::Rtl => run.right_to_left = bool_value(value)?,
            Self::Vertical => {
                run.vertical_align = token(value)?.and_then(direct::VerticalAlign::from_xml)
            },
            Self::Kern => run.kerning = value.map(int).transpose()?.map(direct::HalfPoints),
            Self::Fill => set_fill(&mut run.shading, value)?,
            Self::Shading => set_shading(&mut run.shading, value)?,
            Self::Emphasis => run.emphasis = token(value)?.and_then(direct::Emphasis::from_xml),
            Self::Border => {
                let raw = text(value)?;
                if raw.is_some_and(|s| s.split(';').count() > 4) {
                    return Err(invalid(
                        "a run border takes style, size, color and optional space",
                    ));
                }
                let border = raw.map(parse_border).transpose()?;
                // The public form prints absent size and space as zero. Retain
                // omissions, theme references and other attributes on a no-op.
                if !matches!((run.border, border), (Some(a), Some(b)) if border_value(a) == border_value(b))
                {
                    run.border = border;
                }
            },
            Self::SpecialVanish => run.special_vanish = bool_value(value)?,
            Self::Grid => run.snap_to_grid = bool_value(value)?,
            Self::Effect(kind) => text_effects::apply(run, kind, value)?,
        }
        Ok(())
    }
}

/// A clear background without a foreground. Word writes `w:color="auto"`
/// into such shading, which draws nothing.
pub(in super::super) fn plain(shading: direct::Shading) -> bool {
    shading.pattern == direct::ShadingPattern::Clear
        && matches!(shading.color, None | Some(direct::HexColor::Auto))
        && shading.theme_color.is_none()
        && (shading.fill.is_some() || shading.theme_fill.is_some())
}

/// The fill of plain shading, else `pattern;fill;color` with the theme
/// references that accompany the two colors.
pub(crate) fn shading(shading: direct::Shading) -> Value<'static> {
    if plain(shading)
        && let Some(fill) = shading_fill(shading)
    {
        return fill;
    }
    let mut text = shading_pattern(shading).to_string();
    for (theme, tint, shade, names) in [
        (
            shading.theme_color,
            shading.theme_tint,
            shading.theme_shade,
            ["themeColor", "themeTint", "themeShade"],
        ),
        (
            shading.theme_fill,
            shading.theme_fill_tint,
            shading.theme_fill_shade,
            ["themeFill", "themeFillTint", "themeFillShade"],
        ),
    ] {
        if let Some(theme) = theme {
            let _ = write!(text, ";{}={}", names[0], theme.as_str());
        }
        for (transform, name) in [tint, shade].into_iter().zip(&names[1..]) {
            if let Some(transform) = transform {
                let _ = write!(text, ";{name}={transform:02X}");
            }
        }
    }
    Value::Text(text.into())
}

/// How a dump writes shading that [`shading`] read.
pub(crate) enum Replay<'a> {
    Exact,
    /// The stored colors, without their theme references.
    Colors(&'a str),
    /// A color exists only as a theme reference that no assignment takes.
    Unwritable,
}

pub(crate) fn replay_shading(text: &str) -> Replay<'_> {
    let Some((colors, themes)) = text.find(";theme").map(|at| (&text[..at], &text[at..])) else {
        return Replay::Exact;
    };
    let stored = |color: Option<&str>| !matches!(color, None | Some("" | "auto"));
    let writable = match colors.split_once(';') {
        None => stored(Some(colors)),
        Some((_, channels)) => {
            let mut channels = channels.split(';');
            let (fill, color) = (channels.next(), channels.next());
            (stored(fill) || !themes.contains(";themeFill"))
                && (stored(color)
                    || ![";themeColor", ";themeTint", ";themeShade"]
                        .iter()
                        .any(|name| themes.contains(name)))
        },
    };
    if writable {
        Replay::Colors(colors)
    } else {
        Replay::Unwritable
    }
}

/// Set shading from a fill color or from `pattern;fill;color`.
pub(super) fn set_shading(
    slot: &mut Option<direct::Shading>,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    super::shading::set(slot, text(value)?)
}

pub(super) fn set_fill(
    slot: &mut Option<direct::Shading>,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    if let Some(Scalar::Color(color)) = value
        && matches!(slot.and_then(shading_fill), Some(Value::Color(current)) if current == color)
    {
        return Ok(());
    }
    let next = value.map(color).transpose()?;
    if next.is_none() && slot.is_none_or(|s| s.fill.is_none() && s.theme_fill.is_none()) {
        return Ok(());
    }
    let clear = direct::Shading::new(direct::ShadingPattern::Clear);
    let shading = slot.get_or_insert(clear);
    shading.fill = next.map(|c| c.value);
    shading.theme_fill = next.and_then(|c| c.theme);
    shading.theme_fill_shade = None;
    shading.theme_fill_tint = None;
    let mut rest = *shading;
    rest.color = rest.color.filter(|c| *c != direct::HexColor::Auto);
    if rest == clear {
        *slot = None;
    }
    Ok(())
}

// Only the newly exposed assignments reject repeats. Existing properties
// such as bold support ordered updates in the same assignment list.
pub(crate) fn check(props: &Props<'_>, kind: crate::ElementKind) -> Result<()> {
    use crate::ElementKind::{Run, Style};
    check_effects(props)?;
    if props.len() < 2 {
        return Ok(());
    }
    if kind == crate::ElementKind::Paragraph {
        super::frame::check(props)?;
    }
    if matches!(kind, Run | Style) && props.get(crate::Key::wire("shd")).is_some() {
        let mut seen = false;
        for (key, _) in props.iter() {
            if key.eq_ignore_ascii_case("shd")
                || key.eq_ignore_ascii_case("shading")
                || kind == Run && key.eq_ignore_ascii_case("fill")
            {
                if seen {
                    return Err(super::unsupported("conflicting shading properties")
                        .with_property_wire(key.as_str()));
                }
                seen = true;
            }
        }
    }
    let names = super::super::aliases::character_names(props, kind)?;
    let original = props;
    let props = names.as_ref().unwrap_or(props);
    let has = |name| props.get(crate::Key::wire(name)).is_some();
    let overlaps = |name| match name {
        "vertAlign" => has("superscript") || has("subscript"),
        "rtl" if kind == Run => has("direction"),
        "bidi" => has("direction"),
        "pbdr" => has("pbdr.all"),
        "pbdr.top" | "pbdr.bottom" | "pbdr.left" | "pbdr.right" => has("pbdr") || has("pbdr.all"),
        "font" => {
            has("font.latin")
                || has("font.ascii")
                || has("font.hAnsi")
                || has("font.ea")
                || has("font.asciiTheme")
                || has("font.hAnsiTheme")
                || has("font.eaTheme")
                || kind == crate::ElementKind::Paragraph
                    && props.iter().any(|(key, _)| {
                        key.as_str()
                            .get(..13)
                            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("markRPr.font."))
                            && !key.eq_ignore_ascii_case("markRPr.font.cs")
                            && !key.eq_ignore_ascii_case("markRPr.font.csTheme")
                            && !key.eq_ignore_ascii_case("markRPr.font.hint")
                    })
        },
        "fill" => has("shading"),
        _ => false,
    };
    use crate::format::docx::parts::STYLE_PROPS;
    use crate::format::docx::spec::{RUN_PROPS, index_of};
    const FONT: usize = index_of(RUN_PROPS, "font");
    const KERN: usize = index_of(RUN_PROPS, "kern");
    const GRID: usize = index_of(RUN_PROPS, "snapToGrid");
    const RTL: usize = index_of(STYLE_PROPS, "rtl");
    const LINES: usize = index_of(STYLE_PROPS, "suppressLineNumbers");
    let fields = match kind {
        Run => &RUN_PROPS[FONT..=GRID],
        Style => &STYLE_PROPS[RTL..=LINES],
        _ => &RUN_PROPS[FONT..KERN],
    };
    for field in fields {
        let name = field.name;
        let mut keys = props.iter().filter(|(k, _)| k.eq_ignore_ascii_case(name));
        if keys.next().is_some() && (keys.next().is_some() || overlaps(name)) {
            let error = invalid("repeated or conflicting DOCX formatting properties")
                .with_property_wire(name);
            let related: &[&str] = match name {
                "font" => &["font", "font.ea", "font.eaTheme"],
                "rtl" => &["direction"],
                _ => return Err(error),
            };
            if names.is_some() {
                let aliases = if kind == Run {
                    super::super::RUN_ALIASES
                } else {
                    super::super::PARAGRAPH_ALIASES
                };
                return Err(super::super::aliases::conflicting_aliases(
                    original, aliases, related, error,
                ));
            }
            return Err(error);
        }
    }
    Ok(())
}

/// Each text effect is one value, stated once.
pub(crate) fn check_effects(props: &Props<'_>) -> Result<()> {
    let effect = |key: &str| {
        let mut keys = text_effects::KEYS.iter();
        keys.position(|(name, _)| key.eq_ignore_ascii_case(name))
    };
    let mut seen = [false; text_effects::KEYS.len()];
    for (key, value) in props.iter() {
        let Some(index) = effect(key.as_str()) else {
            continue;
        };
        if std::mem::replace(&mut seen[index], true) || text_effects::is_marked(value) {
            return Err(
                invalid("repeated or malformed DOCX text effect").with_property_wire(key.as_str())
            );
        }
    }
    Ok(())
}

pub(super) fn border(
    p: &mut direct::Paragraph,
    edge: Option<super::ParagraphEdge>,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    use super::ParagraphEdge::{Bar, Between, Bottom, Left, Right, Top};
    let raw = text(value)?.map(|s| s.replace(':', ";"));
    if raw.as_deref().is_some_and(|s| s.split(';').count() > 4) {
        return Err(invalid(
            "a paragraph border takes style, size, color and optional space",
        ));
    }
    let next = raw.as_deref().map(parse_border).transpose()?;
    let borders = p.borders.get_or_insert_default();
    for &side in edge
        .as_ref()
        .map(std::slice::from_ref)
        .unwrap_or(&[Top, Left, Bottom, Right])
    {
        let target = match side {
            Top => &mut borders.top,
            Left => &mut borders.left,
            Bottom => &mut borders.bottom,
            Right => &mut borders.right,
            Between => &mut borders.between,
            Bar => &mut borders.bar,
        };
        if !matches!((*target, next), (Some(a), Some(b)) if border_value(a) == border_value(b)) {
            *target = next;
        }
    }
    if *borders == direct::ParagraphBorders::default() {
        p.borders = None;
    }
    Ok(())
}
