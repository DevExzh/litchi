//! Character, paragraph and border formatting as DOC writer values.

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
    Alignment, Border, BorderStyle, Highlight, LineSpacing, ParaProps, RunProps, StyleKind,
    TabAlignment, TabLeader, TabStop, Underline, VerticalAlign,
};

impl Writer<'_, '_, '_> {
    pub(super) fn paragraph_formatting(
        &self,
        props: &ParaProps,
        direct: &ParaProps,
    ) -> ParagraphFormatting {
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
                Alignment::Justify
                | Alignment::JustifyLow
                | Alignment::JustifyMedium
                | Alignment::JustifyHigh => 3,
                Alignment::Distribute | Alignment::ThaiDistribute => 4,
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
        let _ = direct;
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
        if props.emphasis.is_some() || props.border.is_some() || props.shading.is_some() {
            self.loss_once(
                Category::CharacterFormatting,
                location,
                Reason::NotYetSupported,
            )?;
        }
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
        Underline::Single | Underline::DashLong => UnderlineStyle::Single,
        Underline::Words => UnderlineStyle::WordsOnly,
        Underline::Double | Underline::WavyDouble => UnderlineStyle::Double,
        Underline::Dotted | Underline::DottedHeavy => UnderlineStyle::Dotted,
        Underline::Thick => UnderlineStyle::Thick,
        Underline::Dash | Underline::DashedHeavy | Underline::DashLongHeavy => {
            UnderlineStyle::Dashed
        },
        Underline::DotDash | Underline::DashDotHeavy => UnderlineStyle::DashDot,
        Underline::DotDotDash | Underline::DashDotDotHeavy => UnderlineStyle::DashDotDot,
        Underline::Wave | Underline::WavyHeavy => UnderlineStyle::Wavy,
    }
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
