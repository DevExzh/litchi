//! Character formatting shared by runs, initial paragraph text and styles.

use super::{Setter, bool_value, color, direct, int, invalid, parse_border, text, token};
use crate::format::docx::props::{border_value, hex_color, scheme};
use crate::node::Value;
use crate::value::{Color, ColorContext, Scalar, Tokens};
use crate::{Props, Result};

pub(crate) static ALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["baseline", "superscript", "subscript"],
    &[("sub", 2), ("super", 1)],
);
pub(crate) static EMPHASIS: Tokens = Tokens::new(
    "emphasis",
    &["none", "dot", "comma", "circle", "underDot"],
    &[],
);
pub(crate) const MAX_KERN: i64 = 3277;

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
}

impl Character {
    pub(crate) fn read(self, run: &direct::Run) -> Option<Value<'static>> {
        Some(match self {
            Self::Rtl => Value::Bool(run.right_to_left?),
            Self::Vertical => Value::Token(run.vertical_align?.as_str()),
            Self::Kern => Value::Int(run.kerning?.0),
            Self::Fill => {
                let sh = run.shading?;
                if patterned(sh) {
                    return None;
                }
                Value::Color(fill(sh)?)
            },
            Self::Shading => {
                let sh = run.shading?;
                if !patterned(sh) {
                    return None;
                }
                crate::format::docx::props::shading_pattern(sh)
            },
            Self::Emphasis => Value::Token(run.emphasis?.as_str()),
            Self::Border => border_value(run.border?),
            Self::SpecialVanish => Value::Bool(run.special_vanish?),
            Self::Grid => Value::Bool(run.snap_to_grid?),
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
            Self::Shading => {
                if value.is_none() {
                    run.shading = None;
                } else if let Some(raw) = text(value)?
                    && raw.contains(';')
                {
                    let mut paragraph = direct::Paragraph::default();
                    Setter::ParagraphShading.apply_paragraph(&mut paragraph, value)?;
                    if !matches!((run.shading, paragraph.shading), (Some(a), Some(b))
                            if (a.pattern, a.color, a.fill) == (b.pattern, b.color, b.fill))
                    {
                        run.shading = paragraph.shading;
                    }
                } else {
                    let parsed = text(value)?
                        .map(|raw| {
                            Color::parse(raw, ColorContext::Word).map_err(|_| {
                                invalid("expected a shading color or pattern;fill;color")
                            })
                        })
                        .transpose()?;
                    set_fill(&mut run.shading, parsed.map(Scalar::Color))?;
                }
            },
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
        }
        Ok(())
    }
}

fn patterned(shading: direct::Shading) -> bool {
    shading.pattern != direct::ShadingPattern::Clear
        || shading.color.is_some()
        || shading.fill.is_none() && shading.theme_fill.is_none()
}

pub(crate) fn fill(shading: direct::Shading) -> Option<Color> {
    shading
        .theme_fill
        .and_then(scheme)
        .map(Color::scheme)
        .or_else(|| shading.fill.map(hex_color))
}

pub(crate) fn set_fill(
    slot: &mut Option<direct::Shading>,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    if let Some(Scalar::Color(c)) = value
        && slot.and_then(fill) == Some(c)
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
    if *shading == clear {
        *slot = None;
    }
    Ok(())
}

// Only the newly exposed assignments reject repeats. Existing properties
// such as bold support ordered updates in the same assignment list.
pub(crate) fn check(props: &Props<'_>, kind: crate::ElementKind) -> Result<()> {
    use crate::ElementKind::{Run, Style};
    if props.len() < 2 {
        return Ok(());
    }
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
            return Err(
                invalid("repeated or conflicting DOCX formatting properties")
                    .with_property_wire(name),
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
