use super::decoration;
use crate::word::direction;
use crate::word::highlight;
use crate::word::model::*;
use litchi_core::RGBColor;
use litchi_rtf::raw as r;
use std::collections::HashMap;

/// Page number formats, by their Word code.
pub(super) const PAGE_NUMBERS: [(r::PageNumberFormat, &str); 5] = [
    (r::PageNumberFormat::Decimal, "pgndec"),
    (r::PageNumberFormat::UpperRoman, "pgnucrm"),
    (r::PageNumberFormat::LowerRoman, "pgnlcrm"),
    (r::PageNumberFormat::UpperLetter, "pgnucltr"),
    (r::PageNumberFormat::LowerLetter, "pgnlcltr"),
];

/// The Word code of a page number format, if it has one here.
pub(super) fn page_numbers(format: r::PageNumberFormat) -> Option<NumberFormat> {
    PAGE_NUMBERS
        .iter()
        .position(|(known, _)| *known == format)
        .map(|code| NumberFormat(code as u8))
}

#[derive(Default)]
pub(super) struct Styles {
    pub(super) paragraphs: HashMap<u16, usize>,
    pub(super) characters: HashMap<u16, usize>,
    pub(super) lists: HashMap<i32, usize>,
    /// The paragraph styles with borders or a list, by model index: the
    /// borders, and whether there is a list.
    pub(super) decorated: HashMap<usize, (ParagraphBorders, bool)>,
}

// A neutral language control such as lang9 inherits the matching
// document locale. Keep an unrelated or fully qualified LCID intact.
pub(in crate::word) fn language(id: u16, default: Option<u16>) -> u16 {
    default
        .filter(|primary| id != 0 && id == primary & 0x03ff)
        .unwrap_or(id)
}

pub(super) fn highlight(raw: &r::Tree<'_>, id: u16) -> Option<Highlight> {
    if raw.color_table().is_automatic(id) || (id == 0 && raw.color_table().colors().is_empty()) {
        return Some(Highlight::None);
    }
    highlight::named(rgb(raw, id)?)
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
    /// Switches off the list and the lines of `style` that a paragraph does
    /// not have: RTF states those of a paragraph beside its style.
    pub(super) fn switch_off(&self, props: &mut ParaProps, style: Option<usize>) {
        let Some((style, listed)) = style.and_then(|style| self.decorated.get(&style)) else {
            return;
        };
        if *listed {
            props.numbering.get_or_insert(NumberingRef {
                instance: None,
                level: 0,
            });
        }
        let own = &mut props.borders;
        for (line, of_style) in [
            (&mut own.top, style.top),
            (&mut own.left, style.left),
            (&mut own.bottom, style.bottom),
            (&mut own.right, style.right),
            (&mut own.between, style.between),
            (&mut own.bar, style.bar),
        ] {
            if of_style.is_some_and(|line| line.style != BorderStyle::None) {
                line.get_or_insert(decoration::NO_BORDER);
            }
        }
    }

    pub(super) fn run(&self, f: &r::Formatting, raw: &r::Tree<'_>) -> RunProps {
        let color = |index| rgb(raw, index);
        let name = |id| raw.font_table().get(id).map(|font| font.name.to_string());
        let font = name(f.font_ref);
        // Each script can name its own font. `\af` alone is that of complex
        // text; after `\loch`, `\hich` or `\dbch` it belongs to these.
        let [low, high, east, complex] = f.script_fonts.map(|slot| slot.map(|id| id.get() - 1));
        let split = low.is_some() || high.is_some() || east.is_some();
        let complex = complex.or(f.associated.font_ref.filter(|_| !split));
        // Highlight and character shading can coexist. An arbitrary RTF
        // highlight outside the Word palette can only be shown as shading.
        let highlight = f.highlight_color.and_then(|id| highlight(raw, id));
        let own = f.character_shading.unwrap_or_default();
        let shading = decoration::shading(
            raw,
            own.amount,
            own.pattern,
            own.foreground_color,
            own.background_color
                .or(f.background_color)
                .or(f.highlight_color.filter(|_| highlight.is_none())),
        );
        let mut props = RunProps {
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
                ascii: low.and_then(name).or_else(|| font.clone()),
                high_ansi: high.and_then(name).or(font),
                east_asia: east.and_then(name),
                complex_script: complex.and_then(name),
                hint: None,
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
            border: f
                .character_border
                .and_then(|border| decoration::text_border(&border, raw)),
            emphasis: match f.emphasis_mark {
                r::EmphasisMark::None => None,
                r::EmphasisMark::Dot => Some(Emphasis::Dot),
                r::EmphasisMark::Comma => Some(Emphasis::Comma),
                r::EmphasisMark::Circle => Some(Emphasis::Circle),
                r::EmphasisMark::UnderDot => Some(Emphasis::UnderDot),
            },
            ..Default::default()
        };
        if direction::is_complex(&props) {
            direction::exchange_scripts(&mut props);
            props.fonts.high_ansi.clone_from(&props.fonts.ascii);
        }
        props
    }

    /// The properties of a paragraph of text: without a style it has the
    /// style Normal, number 0.
    pub(super) fn paragraph_of_text(&self, p: &r::Paragraph, raw: &r::Tree<'_>) -> ParaProps {
        let mut props = self.paragraph(p, raw);
        if props.style.is_none() {
            self.switch_off(&mut props, self.paragraphs.get(&0).copied());
        }
        props
    }

    pub(super) fn paragraph(&self, p: &r::Paragraph, raw: &r::Tree<'_>) -> ParaProps {
        let logical = &p.logical_indentation;
        let mut props = ParaProps {
            style: p
                .paragraph_style
                .and_then(|id| self.paragraphs.get(&id).copied()),
            // Without a colour table, cbpat0 is the implicit background.
            // A populated table can instead define an actual colour at zero.
            shading: decoration::shading(
                raw,
                p.shading.amount,
                p.shading.pattern,
                p.shading.foreground_color,
                p.shading
                    .background_color
                    .filter(|&id| id != 0 || !raw.color_table().colors().is_empty()),
            ),
            borders: ParagraphBorders {
                top: decoration::border(&p.borders.top, raw),
                left: decoration::border(&p.borders.left, raw),
                bottom: decoration::border(&p.borders.bottom, raw),
                right: decoration::border(&p.borders.right, raw),
                between: decoration::border(&p.borders.between, raw),
                bar: decoration::border(&p.borders.bar, raw),
            },
            space_before_lines: p
                .spacing_policy
                .list_before
                .and_then(|lines| i16::try_from(lines).ok()),
            space_after_lines: p
                .spacing_policy
                .list_after
                .and_then(|lines| i16::try_from(lines).ok()),
            kinsoku: (p.line_breaking.wrapping == r::ParagraphWrapping::NoCharacterWrap)
                .then_some(false),
            word_wrap: (p.line_breaking.wrapping == r::ParagraphWrapping::NoWordWrap)
                .then_some(false),
            overflow_punctuation: (p.line_breaking.wrapping == r::ParagraphWrapping::NoOverflow)
                .then_some(false),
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
        let style = props.style;
        self.switch_off(&mut props, style);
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

/// A run can restore the document size over a different style size, including
/// the Latin size of a complex-script run. Keep that override in the model.
pub(super) fn direct_run(run: RunProps, paragraph: Option<usize>, doc: &Document) -> RunProps {
    let mut direct = run.minus(&doc.defaults.run);
    if let Some(style) = run
        .style
        .or(paragraph)
        .and_then(|index| doc.styles.get(index))
        && style.run.size != run.size
    {
        direct.size = run.size;
    }
    direct
}
