//! Character, paragraph and border formatting as DOC writer values.

use litchi_doc::body_text::CharacterValue;
use litchi_doc::parts::chp::{HighlightColor, UnderlineStyle};
use litchi_doc::parts::pap::{
    Border as DocBorder, BorderStyle as DocBorderStyle, Borders as DocBorders,
    TabAlignment as DocTabAlignment, TabLeader as DocTabLeader, TabStop as DocTabStop,
};
use litchi_doc::parts::tap::{BorderType, ShadingPattern as DocPattern};
use litchi_doc::writer::{CharacterFormatting, LineSpacing as DocLineSpacing, ParagraphFormatting};

use super::{MAX_TABS, Writer, tables};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::{
    Alignment, Border, BorderStyle, Emphasis, FontHint, Highlight, LineSpacing, ParaProps,
    RunProps, StyleKind, TabAlignment, TabLeader, TabStop, Underline, VerticalAlign,
};

/// Keep display settings on the definition, including when the body
/// already carries the resolved formatting.
pub(super) fn style_properties(
    definition: &mut litchi_doc::writer::StyleDefinition,
    style: &crate::word::model::Style,
) {
    definition.flags.hidden = style.hidden;
    definition.flags.semi_hidden = style.semi_hidden;
    definition.flags.quick_format = style.quick_format;
    definition.flags.unhide_when_used = style.unhide_when_used;
    definition.flags.locked = style.locked;
    if let Some(priority @ 0..=99) = style.priority {
        definition.post_2000 = Some(litchi_doc::StylePost2000 {
            linked_style: None,
            has_original_style: false,
            revision_id: 0,
            html_font_category: 0,
            priority,
        });
    }
}

/// The largest distance that DOC takes.
const MAX_TWIPS: i32 = 31_680;

impl Writer<'_, '_, '_> {
    /// Drops the values that a paragraph or list level of a DOC file does not
    /// hold.
    pub(super) fn limit_paragraph(&mut self, props: &mut ParaProps) {
        let category = Category::ParagraphFormatting;
        let lost = &mut self.lost;
        let distance = -MAX_TWIPS..=MAX_TWIPS;
        for (value, name) in [
            (&mut props.indent_left, "left indent"),
            (&mut props.indent_right, "right indent"),
            (&mut props.indent_first_line, "first line indent"),
        ] {
            value.take_if(|value| !lost.holds(category, name, *value, distance.clone()));
        }
        for (value, name) in [
            (&mut props.space_before, "space before"),
            (&mut props.space_after, "space after"),
        ] {
            value.take_if(|value| !lost.holds(category, name, i32::from(*value), distance.clone()));
        }
        for (value, name) in [
            (&mut props.space_before_lines, "space before in lines"),
            (&mut props.space_after_lines, "space after in lines"),
        ] {
            value.take_if(|value| !lost.holds(category, name, i32::from(*value), -20..=MAX_TWIPS));
        }
        props
            .tabs
            .retain(|tab| lost.holds(category, "tab stop", tab.position, distance.clone()));
        let borders = &mut props.borders;
        for border in [
            &mut borders.top,
            &mut borders.left,
            &mut borders.bottom,
            &mut borders.right,
            &mut borders.between,
            &mut borders.bar,
        ]
        .into_iter()
        .flatten()
        {
            if !lost.holds(
                category,
                "paragraph border distance",
                border.space.into(),
                0..=31,
            ) {
                border.space = 31;
            }
        }
    }

    pub(super) fn paragraph_formatting(&mut self, props: &mut ParaProps) -> ParagraphFormatting {
        self.limit_paragraph(props);
        let mut formatting = ParagraphFormatting {
            style_index: props
                .style
                .filter(|style| {
                    self.model
                        .styles
                        .get(*style)
                        .is_some_and(|style| style.kind == StyleKind::Paragraph)
                })
                .and_then(|style| self.style_slots.get(style).copied().flatten()),
            alignment: props.alignment.map(|alignment| match alignment {
                Alignment::Left => 0,
                Alignment::Center => 1,
                Alignment::Right => 2,
                Alignment::Justify => 3,
                Alignment::Distribute => 4,
                Alignment::JustifyMedium => 5,
                Alignment::JustifyHigh => 7,
                Alignment::JustifyLow => 8,
                Alignment::ThaiDistribute => 9,
            }),
            left_indent_chars: props.indent_left_chars.and_then(|n| i16::try_from(n).ok()),
            right_indent_chars: props.indent_right_chars.and_then(|n| i16::try_from(n).ok()),
            first_line_indent_chars: props
                .indent_first_line_chars
                .and_then(|n| i16::try_from(n).ok()),
            auto_space_east_asian_latin: props.auto_space_east_asian_latin,
            auto_space_east_asian_numbers: props.auto_space_east_asian_numbers,
            left_indent: props.indent_left,
            right_indent: props.indent_right,
            first_line_indent: props.indent_first_line,
            space_before: props.space_before,
            space_after: props.space_after,
            space_before_lines: props.space_before_lines,
            space_after_lines: props.space_after_lines,
            space_before_auto: props.space_before_auto,
            space_after_auto: props.space_after_auto,
            widow_control: props.widow_control,
            keep: props.keep_lines,
            keep_with_next: props.keep_next,
            page_break_before: props.page_break_before,
            bidi: props.bidi,
            outline_level: props.outline_level,
            contextual_spacing: props.contextual_spacing,
            mirror_indents: props.mirror_indents,
            no_line_numbering: props.suppress_line_numbers,
            no_auto_hyphenation: props.suppress_auto_hyphens,
            kinsoku: props.kinsoku,
            word_wrap: props.word_wrap,
            overflow_punctuation: props.overflow_punctuation,
            top_line_punctuation: props.top_line_punctuation,
            line_spacing: props.line_spacing.and_then(|spacing| match spacing {
                LineSpacing::Auto(value) => DocLineSpacing::multiple_240ths(value).ok(),
                LineSpacing::AtLeast(value) => DocLineSpacing::at_least_twips(value).ok(),
                LineSpacing::Exact(value) => DocLineSpacing::exact_twips(value).ok(),
            }),
            ..ParagraphFormatting::default()
        };
        if let Some(numbering) = props.numbering {
            // The list level places the paragraph. Repeating its indents
            // makes other readers treat the paragraph as moved and restart
            // its number.
            if let Some(level) = self.cascade.level(numbering) {
                let level = &level.paragraph;
                if props.indent_left == level.indent_left {
                    formatting.left_indent = None;
                }
                if props.indent_right == level.indent_right {
                    formatting.right_indent = None;
                }
                if props.indent_first_line == level.indent_first_line {
                    formatting.first_line_indent = None;
                }
            }
            formatting.ilvl = Some(numbering.level.min(8));
            formatting.ilfo = Some(
                numbering
                    .instance
                    .map_or(0, |instance| u16::try_from(instance + 1).unwrap_or(0)),
            );
        }
        if let Some(shading) = props.shading {
            formatting.shading = Some(tables::cell_shading(shading));
        }
        formatting.borders = DocBorders {
            top: props.borders.top.map(paragraph_border),
            left: props.borders.left.map(paragraph_border),
            bottom: props.borders.bottom.map(paragraph_border),
            right: props.borders.right.map(paragraph_border),
            between: props.borders.between.map(paragraph_border),
            bar: props.borders.bar.map(paragraph_border),
        };
        formatting.tab_stops_to_add = tab_stops(&props.tabs);
        formatting
    }

    pub(super) fn character_formatting(
        &mut self,
        paragraph_style: Option<usize>,
        direct: &RunProps,
        location: Location,
    ) -> Result<CharacterFormatting> {
        let props = self.cascade.run(paragraph_style, direct);
        if props.revision.is_some() {
            self.loss_once(Category::TrackedChanges, location, Reason::NotYetSupported)?;
        }
        self.lost.note_all(
            Category::CharacterFormatting,
            &[
                (props.complex_script == Some(true), "complex script text"),
                (props.special_vanish == Some(true), "special hidden text"),
                (
                    props.border.is_some_and(|line| text_border(line) != line),
                    "text border",
                ),
            ],
        );
        if props
            .revision
            .as_ref()
            .is_some_and(|revision| revision.kind == crate::word::model::RevisionKind::Deleted)
        {
            // Deleted text is kept, hidden, so its words survive.
            return Ok(CharacterFormatting {
                hidden: Some(true),
                strike: Some(true),
                ..CharacterFormatting::default()
            });
        }
        Ok(self.character_values(props))
    }

    /// The writer's form of resolved run properties.
    pub(super) fn character_values(&self, props: RunProps) -> CharacterFormatting {
        // Readers take the last of two properties that share one attribute:
        // a plain "no double strike" would also switch off the strike. The
        // styles hold no formatting, so "off" needs no property.
        let on = |value: Option<bool>| value.filter(|on| *on);
        let mut values = Vec::new();
        if let Some(color) = props.underline_color {
            values.push(CharacterValue::UnderlineColor(Some([
                color.r, color.g, color.b,
            ])));
        }
        if let Some(emphasis) = props.emphasis {
            values.push(CharacterValue::Emphasis(emphasis_code(emphasis)));
        }
        if let Some(line) = props.border {
            values.push(CharacterValue::Border(paragraph_border(text_border(line))));
        }
        if let Some(shading) = props.shading {
            values.push(CharacterValue::Shading(tables::cell_shading(shading)));
        }
        if let Some(hint) = props.fonts.hint {
            values.push(CharacterValue::FontHint(match hint {
                FontHint::Default => 0,
                FontHint::EastAsia => 1,
                FontHint::ComplexScript => 2,
            }));
        }
        CharacterFormatting {
            style_index: props
                .style
                .filter(|style| {
                    self.model.styles.get(*style).is_some_and(|style| {
                        style.kind == StyleKind::Character
                            && style.builtin
                                != Some(crate::word::model::BuiltinStyle::DefaultParagraphFont)
                    })
                })
                .and_then(|style| self.style_slots.get(style).copied().flatten())
                .filter(|slot| *slot >= 15),
            bold: props.bold,
            italic: props.italic,
            underline: props
                .underline
                .map(|underline| underline != Underline::None),
            underline_style: props.underline.map(underline_style),
            strike: on(props.strike),
            double_strike: on(props.double_strike),
            superscript: props
                .vertical
                .map(|vertical| vertical == VerticalAlign::Superscript),
            subscript: props
                .vertical
                .map(|vertical| vertical == VerticalAlign::Subscript),
            small_caps: on(props.small_caps),
            all_caps: on(props.caps),
            hidden: props.hidden,
            font_size: props.size,
            font_name: props.fonts.ascii,
            other_font: props.fonts.high_ansi,
            east_asian_font: props.fonts.east_asia,
            complex_script_font: props.fonts.complex_script,
            color: props
                .color
                .flatten()
                .map(|color| (color.r, color.g, color.b)),
            highlight: props.highlight.map(highlight),
            language: props.language.latin,
            east_asian_language: props.language.east_asia,
            complex_script_language: props.language.bidi,
            spacing: props.spacing,
            kerning: props.kerning,
            scale: props.scale,
            outline: props.outline,
            shadow: props.shadow,
            emboss: props.emboss,
            imprint: props.imprint,
            no_proof: props.no_proof,
            right_to_left: props.right_to_left,
            bold_complex_script: props.bold_cs,
            italic_complex_script: props.italic_cs,
            complex_script_size: props.size_cs,
            position: props
                .position
                .and_then(|position| litchi_doc::parts::chp::CharacterPosition::new(position).ok()),
            values,
            ..CharacterFormatting::default()
        }
    }
}

/// The tab stops of a paragraph or list level.
pub(super) fn tab_stops(tabs: &[TabStop]) -> Vec<DocTabStop> {
    tabs.iter()
        .filter(|tab| tab.alignment != TabAlignment::Clear)
        .take(MAX_TABS)
        .map(|tab| DocTabStop {
            position: tab.position,
            alignment: match tab.alignment {
                TabAlignment::Center => DocTabAlignment::Center,
                TabAlignment::Right => DocTabAlignment::Right,
                TabAlignment::Decimal => DocTabAlignment::Decimal,
                TabAlignment::Bar => DocTabAlignment::Bar,
                TabAlignment::Left | TabAlignment::Clear => DocTabAlignment::Left,
            },
            leader: match tab.leader {
                TabLeader::None => DocTabLeader::None,
                TabLeader::Dot => DocTabLeader::Dots,
                TabLeader::Hyphen => DocTabLeader::Hyphens,
                TabLeader::Underscore => DocTabLeader::Underline,
                TabLeader::Heavy => DocTabLeader::Heavy,
                TabLeader::MiddleDot => DocTabLeader::MiddleDot,
            },
        })
        .collect()
}

pub(super) const fn underline_style(underline: Underline) -> UnderlineStyle {
    match underline {
        Underline::None => UnderlineStyle::None,
        Underline::Single => UnderlineStyle::Single,
        Underline::Words => UnderlineStyle::WordsOnly,
        Underline::Double => UnderlineStyle::Double,
        Underline::Dotted => UnderlineStyle::Dotted,
        Underline::Thick => UnderlineStyle::Thick,
        Underline::Dash => UnderlineStyle::Dashed,
        Underline::DotDash => UnderlineStyle::DashDot,
        Underline::DotDotDash => UnderlineStyle::DashDotDot,
        Underline::Wave => UnderlineStyle::Wavy,
        Underline::DottedHeavy => UnderlineStyle::DottedHeavy,
        Underline::DashedHeavy => UnderlineStyle::DashedHeavy,
        Underline::DashDotHeavy => UnderlineStyle::DashDotHeavy,
        Underline::DashDotDotHeavy => UnderlineStyle::DashDotDotHeavy,
        Underline::WavyHeavy => UnderlineStyle::WavyHeavy,
        Underline::DashLong => UnderlineStyle::DashLong,
        Underline::WavyDouble => UnderlineStyle::WavyDouble,
        Underline::DashLongHeavy => UnderlineStyle::DashLongHeavy,
    }
}

const fn emphasis_code(emphasis: Emphasis) -> u8 {
    match emphasis {
        Emphasis::None => 0,
        Emphasis::Dot => 1,
        Emphasis::Comma => 2,
        Emphasis::Circle => 3,
        Emphasis::UnderDot => 4,
    }
}

/// A text border within the widths and distances DOC holds.
fn text_border(mut line: Border) -> Border {
    if line.style != BorderStyle::None {
        line.width = line.width.clamp(2, 96);
    }
    line.space = line.space.min(31);
    line
}

pub(super) const fn highlight(color: Highlight) -> HighlightColor {
    match color {
        Highlight::None => HighlightColor::None,
        Highlight::Black => HighlightColor::Black,
        Highlight::Blue => HighlightColor::Blue,
        Highlight::Cyan => HighlightColor::Cyan,
        Highlight::Green => HighlightColor::Green,
        Highlight::Magenta => HighlightColor::Magenta,
        Highlight::Red => HighlightColor::Red,
        Highlight::Yellow => HighlightColor::Yellow,
        Highlight::White => HighlightColor::White,
        Highlight::DarkBlue => HighlightColor::DarkBlue,
        Highlight::DarkCyan => HighlightColor::DarkCyan,
        Highlight::DarkGreen => HighlightColor::DarkGreen,
        Highlight::DarkMagenta => HighlightColor::DarkMagenta,
        Highlight::DarkRed => HighlightColor::DarkRed,
        Highlight::DarkYellow => HighlightColor::DarkYellow,
        Highlight::DarkGray => HighlightColor::DarkGray,
        Highlight::LightGray => HighlightColor::LightGray,
    }
}

pub(super) const fn border_type(style: BorderStyle) -> (BorderType, DocBorderStyle) {
    match style {
        BorderStyle::None => (BorderType::None, DocBorderStyle::None),
        // A thick line is a single line of a larger width.
        BorderStyle::Single | BorderStyle::Thick => (BorderType::Single, DocBorderStyle::Single),
        // DOC code 5, a thin line.
        BorderStyle::Hairline => (BorderType::Thick, DocBorderStyle::Thick),
        BorderStyle::Double => (BorderType::Double, DocBorderStyle::Double),
        BorderStyle::Dotted => (BorderType::Dotted, DocBorderStyle::Dotted),
        BorderStyle::Dashed => (BorderType::Dashed, DocBorderStyle::Dashed),
        BorderStyle::DotDash => (BorderType::DotDash, DocBorderStyle::DotDash),
        BorderStyle::DotDotDash => (BorderType::DotDotDash, DocBorderStyle::DotDotDash),
        BorderStyle::Triple => (BorderType::Triple, DocBorderStyle::Triple),
        BorderStyle::ThinThickSmall => (
            BorderType::ThinThickSmall,
            DocBorderStyle::ThinThickSmallGap,
        ),
        BorderStyle::ThickThinSmall => (
            BorderType::ThickThinSmall,
            DocBorderStyle::ThickThinSmallGap,
        ),
        BorderStyle::ThinThickThinSmall => (
            BorderType::ThinThickThinSmall,
            DocBorderStyle::ThinThickThinSmallGap,
        ),
        BorderStyle::ThinThickMedium => (
            BorderType::ThinThickMedium,
            DocBorderStyle::ThinThickMediumGap,
        ),
        BorderStyle::ThickThinMedium => (
            BorderType::ThickThinMedium,
            DocBorderStyle::ThickThinMediumGap,
        ),
        BorderStyle::ThinThickThinMedium => (
            BorderType::ThinThickThinMedium,
            DocBorderStyle::ThinThickThinMediumGap,
        ),
        BorderStyle::ThinThickLarge => (
            BorderType::ThinThickLarge,
            DocBorderStyle::ThinThickLargeGap,
        ),
        BorderStyle::ThickThinLarge => (
            BorderType::ThickThinLarge,
            DocBorderStyle::ThickThinLargeGap,
        ),
        BorderStyle::ThinThickThinLarge => (
            BorderType::ThinThickThinLarge,
            DocBorderStyle::ThinThickThinLargeGap,
        ),
        BorderStyle::Wave => (BorderType::Wave, DocBorderStyle::Wave),
        BorderStyle::DoubleWave => (BorderType::DoubleWave, DocBorderStyle::DoubleWave),
        BorderStyle::DashSmallGap => (BorderType::DashSmall, DocBorderStyle::DashSmallGap),
        BorderStyle::DashDotStroked => (BorderType::DashDotStroked, DocBorderStyle::DashDotStroked),
        BorderStyle::ThreeDEmboss => (BorderType::Emboss, DocBorderStyle::ThreeDEmboss),
        BorderStyle::ThreeDEngrave => (BorderType::Engrave, DocBorderStyle::ThreeDEngrave),
        BorderStyle::Outset => (BorderType::Outset, DocBorderStyle::Outset),
        BorderStyle::Inset => (BorderType::Inset, DocBorderStyle::Inset),
    }
}

pub(super) fn paragraph_border(border: Border) -> DocBorder {
    DocBorder {
        style: border_type(border.style).1,
        width: border.width,
        color: border.color.map(|color| (color.r, color.g, color.b)),
        spacing: border.space,
        shadow: border.shadow,
        frame: false,
    }
}

/// The DOC shading pattern of an `ipat` code.
pub(super) fn pattern(code: u8) -> DocPattern {
    DocPattern::from_u8(code).unwrap_or(DocPattern::Auto)
}
