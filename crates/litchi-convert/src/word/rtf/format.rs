use crate::word::direction;
use crate::word::model::*;
use litchi_core::RGBColor;
use litchi_rtf::raw as r;
use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Styles {
    pub(super) paragraphs: HashMap<u16, usize>,
    pub(super) characters: HashMap<u16, usize>,
    pub(super) lists: HashMap<i32, usize>,
}

// A neutral language control such as lang9 inherits the matching
// document locale. Keep an unrelated or fully qualified LCID intact.
pub(in crate::word) fn language(id: u16, default: Option<u16>) -> u16 {
    default
        .filter(|primary| id != 0 && id == primary & 0x03ff)
        .unwrap_or(id)
}

const HIGHLIGHTS: &[(Highlight, RGBColor)] = &[
    (Highlight::Black, RGBColor::new(0, 0, 0)),
    (Highlight::Blue, RGBColor::new(0, 0, 255)),
    (Highlight::Cyan, RGBColor::new(0, 255, 255)),
    (Highlight::Green, RGBColor::new(0, 255, 0)),
    (Highlight::Magenta, RGBColor::new(255, 0, 255)),
    (Highlight::Red, RGBColor::new(255, 0, 0)),
    (Highlight::Yellow, RGBColor::new(255, 255, 0)),
    (Highlight::White, RGBColor::new(255, 255, 255)),
    (Highlight::DarkBlue, RGBColor::new(0, 0, 128)),
    (Highlight::DarkCyan, RGBColor::new(0, 128, 128)),
    (Highlight::DarkGreen, RGBColor::new(0, 128, 0)),
    (Highlight::DarkMagenta, RGBColor::new(128, 0, 128)),
    (Highlight::DarkRed, RGBColor::new(128, 0, 0)),
    (Highlight::DarkYellow, RGBColor::new(128, 128, 0)),
    (Highlight::DarkGray, RGBColor::new(128, 128, 128)),
    (Highlight::LightGray, RGBColor::new(192, 192, 192)),
];

pub(super) fn highlight_color(value: Highlight) -> Option<RGBColor> {
    HIGHLIGHTS
        .iter()
        .find_map(|&(kind, color)| (kind == value).then_some(color))
}

pub(super) fn highlight(raw: &r::Tree<'_>, id: u16) -> Option<Highlight> {
    if raw.color_table().is_automatic(id) || (id == 0 && raw.color_table().colors().is_empty()) {
        return Some(Highlight::None);
    }
    let color = rgb(raw, id)?;
    HIGHLIGHTS
        .iter()
        .find_map(|&(kind, rgb)| (color == rgb).then_some(kind))
}

pub(super) fn rgb(raw: &r::Tree<'_>, id: u16) -> Option<RGBColor> {
    let t = raw.color_table();
    if t.is_automatic(id) {
        return None;
    }
    let c = t.colors().get(usize::from(id))?;
    Some(RGBColor::new(c.red, c.green, c.blue))
}

impl Styles {
    pub(super) fn run(&self, f: &r::Formatting, raw: &r::Tree<'_>) -> RunProps {
        let color = |index| rgb(raw, index);
        let font = raw
            .font_table()
            .get(f.font_ref)
            .map(|font| font.name.to_string());
        // Highlight and character shading can coexist. An arbitrary RTF
        // highlight outside the Word palette can only be shown as shading.
        let highlight = f.highlight_color.and_then(|id| highlight(raw, id));
        let shading = f
            .character_shading
            .and_then(|s| s.background_color)
            .or(f.background_color)
            .or(f.highlight_color.filter(|_| highlight.is_none()))
            .map(|index| Shading {
                color: None,
                fill: color(index),
                pattern: ShadingPattern(0),
            });
        RunProps {
            style: f
                .character_style
                .and_then(|v| self.characters.get(&v).copied()),
            bold: Some(f.bold),
            bold_cs: f.associated.bold,
            italic_cs: f.associated.italic,
            size_cs: f.associated.font_size.map(|size| size.get()),
            italic: Some(f.italic),
            underline: Some(underline(f.underline)),
            strike: Some(f.strike),
            double_strike: Some(f.double_strike),
            caps: Some(f.all_caps),
            small_caps: Some(f.smallcaps),
            hidden: Some(f.hidden),
            outline: Some(f.outline),
            shadow: f.shadow.then_some(true),
            emboss: f.emboss.then_some(true),
            imprint: f.imprint.then_some(true),
            no_proof: f.no_proof.then_some(true),
            position: match f.character_positioning.baseline {
                r::CharacterBaseline::RaisedHalfPoints(n) => i16::try_from(n).ok(),
                r::CharacterBaseline::LoweredHalfPoints(n) => i16::try_from(n).ok().map(|v| -v),
                _ => None,
            },
            vertical: if f.superscript {
                Some(VerticalAlign::Superscript)
            } else if f.subscript {
                Some(VerticalAlign::Subscript)
            } else {
                None
            },
            size: Some(f.font_size.get()),
            fonts: Fonts {
                ascii: font.clone(),
                high_ansi: font,
                complex_script: f
                    .associated
                    .font_ref
                    .and_then(|id| raw.font_table().get(id))
                    .map(|font| font.name.to_string()),
                ..Default::default()
            },
            color: Some(color(f.color_ref)),
            underline_color: f.underline_color.and_then(color),
            highlight,
            shading,
            spacing: match f.character_positioning.expansion {
                r::CharacterExpansion::QuarterPoints(n) => n.checked_mul(5),
                r::CharacterExpansion::Twips(n) => Some(n),
                r::CharacterExpansion::None => None,
            },
            kerning: (f.kerning > 0)
                .then(|| u16::try_from(f.kerning).ok())
                .flatten(),
            scale: (f.char_scale > 0 && f.char_scale != 100)
                .then(|| u16::try_from(f.char_scale).ok())
                .flatten(),
            language: Languages {
                latin: f.language.map(|v| {
                    language(
                        v.value(),
                        raw.language_defaults().primary.map(|l| l.value()),
                    )
                }),
                east_asia: f.east_asian_language.map(|v| v.value()),
                bidi: f.associated.language.map(|lang| lang.value()),
            },
            right_to_left: f.direction.map(|v| v == r::TextDirection::RightToLeft),
            complex_script: f.complex_script,
            ..Default::default()
        }
    }

    pub(super) fn paragraph(&self, p: &r::Paragraph, raw: &r::Tree<'_>) -> ParaProps {
        let logical = &p.logical_indentation;
        let mut props = ParaProps {
            style: p
                .paragraph_style
                .and_then(|id| self.paragraphs.get(&id).copied()),
            // Without a colour table, cbpat0 is the implicit background.
            // A populated table can instead define an actual colour at zero.
            shading: p
                .shading
                .background_color
                .filter(|&id| id != 0 || !raw.color_table().colors().is_empty())
                .map(|id| Shading {
                    fill: rgb(raw, id),
                    color: None,
                    pattern: ShadingPattern(0),
                }),
            alignment: Some(match p.alignment {
                r::Alignment::Left => Alignment::Left,
                r::Alignment::Right => Alignment::Right,
                r::Alignment::Center => Alignment::Center,
                r::Alignment::Justify => Alignment::Justify,
            }),
            indent_left: Some(p.indentation.left),
            indent_right: Some(p.indentation.right),
            indent_first_line: Some(p.indentation.first_line),
            indent_first_line_chars: logical.first_line_character_units,
            indent_left_chars: logical.left_character_units,
            indent_right_chars: logical.right_character_units,
            mirror_indents: logical.mirrored.then_some(true),
            space_before_auto: p.spacing_policy.automatic_before.then_some(true),
            space_after_auto: p.spacing_policy.automatic_after.then_some(true),
            contextual_spacing: p.spacing_policy.contextual_spacing.then_some(true),
            auto_space_east_asian_latin: p.line_breaking.auto_space_alphabetic.then_some(true),
            auto_space_east_asian_numbers: p.line_breaking.auto_space_numbers.then_some(true),
            suppress_auto_hyphens: p.line_breaking.automatic_hyphenation.then_some(false),
            space_before: u16::try_from(p.spacing.before).ok(),
            space_after: u16::try_from(p.spacing.after).ok(),
            line_spacing: u16::try_from(p.spacing.line.unsigned_abs())
                .ok()
                .filter(|v| *v > 0)
                .map(|v| {
                    if p.spacing.line_multiple {
                        LineSpacing::Auto(v)
                    } else if p.spacing.line < 0 {
                        LineSpacing::Exact(v)
                    } else {
                        LineSpacing::AtLeast(v)
                    }
                }),
            keep_next: Some(p.keep_next),
            keep_lines: Some(p.keep_together),
            page_break_before: Some(p.page_break_before),
            widow_control: Some(p.widow_control),
            suppress_line_numbers: p.no_line_numbering.then_some(true),
            outline_level: p.outline_level,
            bidi: p.direction.map(|v| v == r::TextDirection::RightToLeft),
            numbering: p.list_override.and_then(|id| {
                self.lists.get(&id).map(|&i| NumberingRef {
                    instance: Some(i),
                    level: p.list_level.unwrap_or(0),
                })
            }),
            tabs: p
                .tab_stops
                .as_slice()
                .iter()
                .map(|t| TabStop {
                    position: t.position,
                    alignment: match t.alignment {
                        r::TabAlignment::Left => TabAlignment::Left,
                        r::TabAlignment::Right => TabAlignment::Right,
                        r::TabAlignment::Center => TabAlignment::Center,
                        r::TabAlignment::Decimal => TabAlignment::Decimal,
                        r::TabAlignment::Bar => TabAlignment::Bar,
                    },
                    leader: match t.leader {
                        r::TabLeader::None => TabLeader::None,
                        r::TabLeader::Dot => TabLeader::Dot,
                        r::TabLeader::MiddleDot => TabLeader::MiddleDot,
                        r::TabLeader::Hyphen => TabLeader::Hyphen,
                        r::TabLeader::Underscore => TabLeader::Underscore,
                        _ => TabLeader::Heavy,
                    },
                })
                .collect(),
            ..Default::default()
        };
        let side = props.alignment;
        let rtl = props.bidi.unwrap_or(false);
        direction::resolve(
            &mut props,
            rtl,
            side,
            direction::Source::Rtf {
                start: logical.start,
                end: logical.end,
            },
        );
        props
    }
}

fn underline(v: r::UnderlineStyle) -> Underline {
    use r::UnderlineStyle as U;
    match v {
        U::None => Underline::None,
        U::Single | U::Hairline => Underline::Single,
        U::Double => Underline::Double,
        U::Dotted => Underline::Dotted,
        U::Dashed => Underline::Dash,
        U::DashDot => Underline::DotDash,
        U::DashDotDot => Underline::DotDotDash,
        U::Words => Underline::Words,
        U::Thick => Underline::Thick,
        U::Wave => Underline::Wave,
        U::ThickDotted => Underline::DottedHeavy,
        U::ThickDashed => Underline::DashedHeavy,
        U::ThickDashDot => Underline::DashDotHeavy,
        U::ThickDashDotDot => Underline::DashDotDotHeavy,
        U::ThickLongDash => Underline::DashLongHeavy,
        U::LongDash => Underline::DashLong,
        U::HeavyWave => Underline::WavyHeavy,
        U::DoubleWave => Underline::WavyDouble,
    }
}
