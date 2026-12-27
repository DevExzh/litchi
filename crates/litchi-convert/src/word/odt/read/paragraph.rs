//! Paragraph properties of a style.

use super::styles::{border, padding, rounded_u16, shade};
use super::*;

pub(super) fn paragraph_props(
    n: Element<'_>,
    p: &mut ParaProps,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
    mut default_tab: Option<&mut Option<u16>>,
) -> Result<()> {
    // Word has a single on/off switch for both margins of a page.
    let widows = n.attribute((FONS, "widows"));
    let orphans = n.attribute((FONS, "orphans"));
    if let Some(lines) = widows.or(orphans) {
        if widows.zip(orphans).is_some_and(|(w, o)| w != o) || !matches!(lines, "1" | "2") {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        p.widow_control = Some(!matches!(lines, "0" | "1"));
    }
    // Explicit edges override the shorthand in either XML order.
    if let Some(value) = n.attribute((FONS, "border")) {
        let common = border(value);
        p.borders.top = common;
        p.borders.bottom = common;
        p.borders.left = common;
        p.borders.right = common;
    }
    for a in n.properties() {
        let v = a.value();
        let unsigned = || twips(v)?.try_into().ok();
        let key = (a.namespace().unwrap_or(""), a.name());
        let unmapped_length = match key {
            (FONS, "margin-left" | "margin-right" | "text-indent") => twips(v).is_none(),
            (FONS, "margin-top" | "margin-bottom") | (STYLENS, "line-height-at-least") => {
                unsigned().is_none()
            },
            _ => false,
        };
        if unmapped_length {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
        match key {
            (STYLENS, "tab-stop-distance") => {
                if let Some(slot) = default_tab.as_deref_mut()
                    && let Some(value) = unsigned().filter(|v| *v > 0)
                {
                    *slot = Some(value);
                } else {
                    rec.degraded(
                        Category::ParagraphFormatting,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                }
            },
            (FONS, "text-align") => {
                p.alignment = Some(match v {
                    "right" | "end" => Alignment::Right,
                    "center" => Alignment::Center,
                    "justify" => Alignment::Justify,
                    _ => Alignment::Left,
                })
            },
            (FONS, "margin-left") => p.indent_left = twips(v),
            (FONS, "margin-right") => p.indent_right = twips(v),
            (FONS, "text-indent") => p.indent_first_line = twips(v),
            (FONS, "margin-top") => p.space_before = unsigned(),
            (FONS, "margin-bottom") => p.space_after = unsigned(),
            (FONS, "line-height") => {
                p.line_spacing = if v == "normal" {
                    Some(LineSpacing::Auto(240))
                } else if let Some(percent) = v.trim().strip_suffix('%') {
                    let value = percent
                        .parse::<f64>()
                        .ok()
                        .and_then(|n| rounded_u16(n * 2.4));
                    if value.is_some_and(|(_, rounded)| rounded) {
                        rec.degraded(
                            Category::ParagraphFormatting,
                            Location::Document,
                            Reason::Rounded,
                        )?;
                    }
                    value.map(|(scaled, _)| LineSpacing::Auto(scaled))
                } else {
                    unsigned().map(LineSpacing::Exact)
                };
                if p.line_spacing.is_none() {
                    rec.degraded(
                        Category::ParagraphFormatting,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
                }
            },
            (STYLENS, "line-height-at-least") => {
                p.line_spacing = unsigned().map(LineSpacing::AtLeast)
            },
            (FONS, "keep-with-next") => p.keep_next = Some(v == "always"),
            (FONS, "keep-together") => p.keep_lines = Some(v == "always"),
            (FONS, "break-before") if matches!(v, "page" | "auto") => {
                p.page_break_before = Some(v == "page")
            },
            (FONS, "orphans" | "widows") => {},
            (FONS, "background-color") => p.shading = shade(v),
            (STYLENS, "writing-mode") => p.bidi = Some(v == "rl-tb"),
            (STYLENS, "contextual-spacing") => p.contextual_spacing = Some(v == "true"),
            (STYLENS, "line-break") => p.kinsoku = Some(v == "strict"),
            (STYLENS, "punctuation-wrap") => p.overflow_punctuation = Some(v == "hanging"),
            (STYLENS, "text-autospace") => {
                p.auto_space_east_asian_latin = Some(v != "none");
                p.auto_space_east_asian_numbers = Some(v != "none");
            },
            (STYLENS, "page-number")
                if v == "auto"
                    || n.raw.parent_element().is_some_and(|style| {
                        style
                            .attribute((STYLENS, "master-page-name"))
                            .is_some_and(|name| !name.is_empty())
                    }) => {},
            (
                FONS,
                "padding" | "padding-left" | "padding-right" | "padding-top" | "padding-bottom",
            ) => {},
            (TEXTNS, "number-lines") => p.suppress_line_numbers = Some(v == "false"),
            (FONS, "border") => {},
            (FONS, "border-left") => p.borders.left = border(v),
            (FONS, "border-right") => p.borders.right = border(v),
            (FONS, "border-top") => p.borders.top = border(v),
            (FONS, "border-bottom") => p.borders.bottom = border(v),
            _ => rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?,
        }
    }
    for (side, line) in [
        ("-top", &mut p.borders.top),
        ("-left", &mut p.borders.left),
        ("-bottom", &mut p.borders.bottom),
        ("-right", &mut p.borders.right),
    ] {
        if let Some(line) = line.as_mut().filter(|line| line.style != BorderStyle::None) {
            line.space = padding(n, side);
        }
    }
    for c in n.children().filter(Element::is_element) {
        if !c.has_tag_name((STYLENS, "tab-stops")) {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
            continue;
        }
        c.consume();
        for t in c.children().filter(Element::is_element) {
            if t.has_tag_name((STYLENS, "tab-stop")) {
                t.consume();
            }
            if let Some(position) = t.attribute((STYLENS, "position")).and_then(twips) {
                budget.reserve(&mut p.tabs, 1)?;
                p.tabs.push(TabStop {
                    position,
                    alignment: match t.attribute((STYLENS, "type")) {
                        Some("right") => TabAlignment::Right,
                        Some("center") => TabAlignment::Center,
                        Some("char") => TabAlignment::Decimal,
                        _ => TabAlignment::Left,
                    },
                    leader: match t.attribute((STYLENS, "leader-style")) {
                        Some("dotted") => TabLeader::Dot,
                        Some("dash") => TabLeader::Hyphen,
                        Some("solid") => TabLeader::Underscore,
                        _ => TabLeader::None,
                    },
                });
            }
        }
    }
    Ok(())
}
