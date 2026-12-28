//! DOC character, paragraph and table properties as model values.

use litchi_core::{RGBColor, VerticalPosition};
use litchi_doc::parts::chp::{
    CharacterBorder, CharacterBorderStyle, CharacterColor, CharacterProperties,
    CharacterScriptHint, CharacterShading, CharacterShadingPattern, HighlightColor, UnderlineStyle,
};
use litchi_doc::parts::pap::{
    Border as PapBorder, BorderStyle as PapBorderStyle, Justification, LineSpacingType,
    ParagraphFlag, ParagraphFlags, ParagraphProperties, TabAlignment as PapTabAlignment,
    TabLeader as PapTabLeader,
};
use litchi_doc::parts::tap::{BorderStyle as TapBorder, BorderType, CellShading};

use crate::word::model::{
    Alignment, Border, BorderStyle, Emphasis, FontHint, Highlight, LineSpacing, ParaProps,
    ParagraphBorders, RunProps, Shading, ShadingPattern, TabAlignment, TabLeader, TabStop,
    Underline, VerticalAlign,
};

/// Resolves font indices to names.
pub(super) trait FontNames {
    fn font(&self, index: u16) -> Option<String>;
}

const fn rgb((red, green, blue): (u8, u8, u8)) -> RGBColor {
    RGBColor::new(red, green, blue)
}

const fn character_color(color: CharacterColor) -> Option<RGBColor> {
    match color {
        CharacterColor::Rgb(red, green, blue) => Some(RGBColor::new(red, green, blue)),
        CharacterColor::Automatic | CharacterColor::ReservedPaletteIndex(_) => None,
    }
}

impl super::Reader<'_, '_, '_> {
    /// Keep the same style inheritance for ordinary runs and paragraph marks.
    pub(super) fn direct_format(&mut self, paragraph: u16, chp: &CharacterProperties) -> RunProps {
        let own = run_props(chp, &*self);
        let mut props = match self.run_bases.get(&(paragraph, chp.style_index)) {
            Some(base) => own.minus(base),
            None => own.minus(&self.run_base(paragraph, chp.style_index)),
        };
        props.style = chp
            .style_index
            .and_then(|index| self.styles.get(&index).copied());
        props
    }
}

/// The model value of a DOC character property set.
pub(super) fn run_props(chp: &CharacterProperties, fonts: &dyn FontNames) -> RunProps {
    let mut props = RunProps {
        bold: chp.is_bold,
        bold_cs: chp.is_bold_bidi,
        italic: chp.is_italic,
        italic_cs: chp.is_italic_bidi,
        underline: Some(underline(chp.underline)),
        underline_color: chp.underline_color.and_then(character_color),
        strike: chp.is_strikethrough,
        double_strike: chp.is_double_strikethrough,
        caps: chp.is_all_caps,
        small_caps: chp.is_small_caps,
        hidden: chp.is_vanish.or(chp.is_hidden),
        outline: chp.is_outline,
        shadow: chp.is_shadow,
        emboss: chp.is_emboss,
        imprint: chp.is_imprint,
        no_proof: chp.is_no_proof,
        vertical: Some(match chp.vertical_position {
            VerticalPosition::Normal => VerticalAlign::Baseline,
            VerticalPosition::Superscript => VerticalAlign::Superscript,
            VerticalPosition::Subscript => VerticalAlign::Subscript,
        }),
        position: Some(chp.position.half_points()),
        size: chp.font_size,
        size_cs: chp.font_size_bidi,
        color: Some(chp.color.map(rgb)),
        highlight: chp.highlight.map(highlight),
        shading: chp.shading.map(character_shading),
        border: chp.border.map(character_border),
        spacing: chp.char_spacing,
        kerning: chp.kerning,
        scale: chp.char_scale,
        right_to_left: chp.is_bidi,
        complex_script: chp.is_complex_scripts,
        ..RunProps::default()
    };
    props.fonts.ascii = chp.font_index.and_then(|index| fonts.font(index));
    props.fonts.high_ansi = chp
        .font_index_other
        .or(chp.font_index)
        .and_then(|index| fonts.font(index));
    props.fonts.east_asia = chp.font_index_fe.and_then(|index| fonts.font(index));
    props.fonts.complex_script = chp.font_index_bidi.and_then(|index| fonts.font(index));
    props.fonts.hint = chp.script_hint.and_then(|hint| match hint {
        CharacterScriptHint::Default => None,
        CharacterScriptHint::FarEast => Some(FontHint::EastAsia),
        CharacterScriptHint::ComplexScript => Some(FontHint::ComplexScript),
        CharacterScriptHint::Reserved(_) => None,
    });
    props.language.latin = chp.language_id;
    props.language.east_asia = chp.language_id_fe;
    props.language.bidi = chp.language_id_bidi;
    props
}

/// The emphasis mark of a `sprmCKcd` code.
pub(super) const fn emphasis(code: u8) -> Option<Emphasis> {
    match code {
        1 => Some(Emphasis::Dot),
        2 => Some(Emphasis::Comma),
        3 => Some(Emphasis::Circle),
        4 => Some(Emphasis::UnderDot),
        _ => None,
    }
}

const fn underline(style: UnderlineStyle) -> Underline {
    match style {
        UnderlineStyle::None => Underline::None,
        UnderlineStyle::Single => Underline::Single,
        UnderlineStyle::Double => Underline::Double,
        UnderlineStyle::Dotted => Underline::Dotted,
        UnderlineStyle::Dashed => Underline::Dash,
        UnderlineStyle::Wavy => Underline::Wave,
        UnderlineStyle::Thick => Underline::Thick,
        UnderlineStyle::WordsOnly => Underline::Words,
        UnderlineStyle::DashDot => Underline::DotDash,
        UnderlineStyle::DashDotDot => Underline::DotDotDash,
        UnderlineStyle::DottedHeavy => Underline::DottedHeavy,
        UnderlineStyle::DashedHeavy => Underline::DashedHeavy,
        UnderlineStyle::DashDotHeavy => Underline::DashDotHeavy,
        UnderlineStyle::DashDotDotHeavy => Underline::DashDotDotHeavy,
        UnderlineStyle::WavyHeavy => Underline::WavyHeavy,
        UnderlineStyle::DashLong => Underline::DashLong,
        UnderlineStyle::WavyDouble => Underline::WavyDouble,
        UnderlineStyle::DashLongHeavy => Underline::DashLongHeavy,
    }
}

const fn highlight(color: HighlightColor) -> Highlight {
    match color {
        HighlightColor::None => Highlight::None,
        HighlightColor::Black => Highlight::Black,
        HighlightColor::Blue => Highlight::Blue,
        HighlightColor::Cyan => Highlight::Cyan,
        HighlightColor::Green => Highlight::Green,
        HighlightColor::Magenta => Highlight::Magenta,
        HighlightColor::Red => Highlight::Red,
        HighlightColor::Yellow => Highlight::Yellow,
        HighlightColor::White => Highlight::White,
        HighlightColor::DarkBlue => Highlight::DarkBlue,
        HighlightColor::DarkCyan => Highlight::DarkCyan,
        HighlightColor::DarkGreen => Highlight::DarkGreen,
        HighlightColor::DarkMagenta => Highlight::DarkMagenta,
        HighlightColor::DarkRed => Highlight::DarkRed,
        HighlightColor::DarkYellow => Highlight::DarkYellow,
        HighlightColor::DarkGray => Highlight::DarkGray,
        HighlightColor::LightGray => Highlight::LightGray,
    }
}

fn character_shading(shading: CharacterShading) -> Shading {
    Shading {
        color: character_color(shading.foreground_color),
        fill: character_color(shading.background_color),
        pattern: ShadingPattern(pattern_code(shading.pattern)),
    }
}

fn character_border(border: CharacterBorder) -> Border {
    let style = match border.style {
        CharacterBorderStyle::Single => BorderStyle::Single,
        CharacterBorderStyle::Double => BorderStyle::Double,
        CharacterBorderStyle::Thin => BorderStyle::Hairline,
        CharacterBorderStyle::Dotted => BorderStyle::Dotted,
        CharacterBorderStyle::Dashed => BorderStyle::Dashed,
        CharacterBorderStyle::DotDash => BorderStyle::DotDash,
        CharacterBorderStyle::DotDotDash => BorderStyle::DotDotDash,
        CharacterBorderStyle::Triple => BorderStyle::Triple,
        CharacterBorderStyle::ThinThickSmallGap => BorderStyle::ThinThickSmall,
        CharacterBorderStyle::ThickThinSmallGap => BorderStyle::ThickThinSmall,
        CharacterBorderStyle::ThinThickThinSmallGap => BorderStyle::ThinThickThinSmall,
        CharacterBorderStyle::ThinThickMediumGap => BorderStyle::ThinThickMedium,
        CharacterBorderStyle::ThickThinMediumGap => BorderStyle::ThickThinMedium,
        CharacterBorderStyle::ThinThickThinMediumGap => BorderStyle::ThinThickThinMedium,
        CharacterBorderStyle::ThinThickLargeGap => BorderStyle::ThinThickLarge,
        CharacterBorderStyle::ThickThinLargeGap => BorderStyle::ThickThinLarge,
        CharacterBorderStyle::ThinThickThinLargeGap => BorderStyle::ThinThickThinLarge,
        CharacterBorderStyle::Wave => BorderStyle::Wave,
        CharacterBorderStyle::DoubleWave => BorderStyle::DoubleWave,
        CharacterBorderStyle::DashSmallGap => BorderStyle::DashSmallGap,
        CharacterBorderStyle::DashDotStroked => BorderStyle::DashDotStroked,
        CharacterBorderStyle::ThreeDEmboss => BorderStyle::ThreeDEmboss,
        CharacterBorderStyle::ThreeDEngrave => BorderStyle::ThreeDEngrave,
        CharacterBorderStyle::Outset => BorderStyle::Outset,
        CharacterBorderStyle::Inset => BorderStyle::Inset,
        CharacterBorderStyle::Reserved(_) => BorderStyle::Single,
    };
    Border {
        style,
        width: border.width,
        space: border.spacing,
        color: character_color(border.color),
        shadow: border.has_shadow,
    }
}

/// The model value of a DOC paragraph property set.
///
/// Some switches are on when a document does not state them, but read as off:
/// `stated` tells such a switch from one that is really off.
pub(super) fn para_props(pap: &ParagraphProperties, stated: ParagraphFlags) -> ParaProps {
    let switch = |flag, on: bool| stated.get(flag, pap).or(on.then_some(true));
    ParaProps {
        alignment: Some(alignment(pap.justification)),
        indent_left: pap.indent_left,
        indent_right: pap.indent_right,
        indent_first_line: pap.indent_first_line,
        indent_left_chars: pap.indent_left_chars.map(i32::from),
        indent_right_chars: pap.indent_right_chars.map(i32::from),
        indent_first_line_chars: pap.indent_first_line_chars.map(i32::from),
        space_before: pap.space_before,
        space_after: pap.space_after,
        space_before_lines: pap.space_before_lines,
        space_after_lines: pap.space_after_lines,
        space_before_auto: Some(pap.space_before_auto),
        space_after_auto: Some(pap.space_after_auto),
        line_spacing: line_spacing(pap),
        keep_next: Some(pap.keep_with_next),
        keep_lines: Some(pap.keep_on_page),
        page_break_before: Some(pap.page_break_before),
        widow_control: switch(ParagraphFlag::WidowControl, pap.widow_control),
        contextual_spacing: Some(pap.contextual_spacing),
        suppress_line_numbers: Some(pap.no_line_numbering),
        suppress_auto_hyphens: Some(pap.no_auto_hyph),
        mirror_indents: Some(pap.mirror_indents),
        bidi: Some(pap.bi_directional),
        kinsoku: switch(ParagraphFlag::Kinsoku, pap.kinsoku),
        word_wrap: switch(ParagraphFlag::WordWrap, pap.word_wrap),
        overflow_punctuation: switch(ParagraphFlag::OverflowPunct, pap.overflow_punct),
        top_line_punctuation: Some(pap.top_line_punct),
        auto_space_east_asian_latin: switch(ParagraphFlag::AutoSpaceDE, pap.auto_space_de),
        auto_space_east_asian_numbers: switch(ParagraphFlag::AutoSpaceDN, pap.auto_space_dn),
        outline_level: pap.outline_level.filter(|level| *level < 9),
        tabs: pap.tab_stops.iter().map(tab_stop).collect(),
        borders: ParagraphBorders {
            top: pap.borders.top.and_then(paragraph_border),
            left: pap.borders.left.and_then(paragraph_border),
            bottom: pap.borders.bottom.and_then(paragraph_border),
            right: pap.borders.right.and_then(paragraph_border),
            between: pap.borders.between.and_then(paragraph_border),
            bar: pap.borders.bar.and_then(paragraph_border),
        },
        shading: pap.shading.map(cell_shading),
        ..ParaProps::default()
    }
}

const fn alignment(justification: Justification) -> Alignment {
    match justification {
        Justification::Left => Alignment::Left,
        Justification::Center => Alignment::Center,
        Justification::Right => Alignment::Right,
        Justification::Justified | Justification::Indented => Alignment::Justify,
        Justification::Distributed => Alignment::Distribute,
        Justification::MediumKashida => Alignment::JustifyMedium,
        Justification::HighKashida => Alignment::JustifyHigh,
        Justification::LowKashida => Alignment::JustifyLow,
        Justification::ThaiDistributed => Alignment::ThaiDistribute,
    }
}

fn line_spacing(pap: &ParagraphProperties) -> Option<LineSpacing> {
    let value = pap.line_spacing?;
    Some(match pap.line_spacing_type {
        LineSpacingType::Single
        | LineSpacingType::OnePointFive
        | LineSpacingType::Double
        | LineSpacingType::Multiple => LineSpacing::Auto(value.unsigned_abs()),
        LineSpacingType::AtLeast => LineSpacing::AtLeast(value.unsigned_abs()),
        LineSpacingType::Exactly => LineSpacing::Exact(value.unsigned_abs()),
    })
}

const fn tab_stop(tab: &litchi_doc::parts::pap::TabStop) -> TabStop {
    TabStop {
        position: tab.position,
        alignment: match tab.alignment {
            PapTabAlignment::Left | PapTabAlignment::List => TabAlignment::Left,
            PapTabAlignment::Center => TabAlignment::Center,
            PapTabAlignment::Right => TabAlignment::Right,
            PapTabAlignment::Decimal => TabAlignment::Decimal,
            PapTabAlignment::Bar => TabAlignment::Bar,
        },
        leader: match tab.leader {
            PapTabLeader::None | PapTabLeader::DefaultLeader => TabLeader::None,
            PapTabLeader::Dots => TabLeader::Dot,
            PapTabLeader::Hyphens => TabLeader::Hyphen,
            PapTabLeader::Underline => TabLeader::Underscore,
            PapTabLeader::Heavy => TabLeader::Heavy,
            PapTabLeader::MiddleDot => TabLeader::MiddleDot,
        },
    }
}

fn paragraph_border(border: PapBorder) -> Option<Border> {
    let style = match border.style {
        // A line that is switched off hides that of a style.
        PapBorderStyle::None => BorderStyle::None,
        PapBorderStyle::Single => BorderStyle::Single,
        // The code for a thin line.
        PapBorderStyle::Thick => BorderStyle::Hairline,
        PapBorderStyle::Double => BorderStyle::Double,
        PapBorderStyle::Dotted => BorderStyle::Dotted,
        PapBorderStyle::Dashed => BorderStyle::Dashed,
        PapBorderStyle::DotDash => BorderStyle::DotDash,
        PapBorderStyle::DotDotDash => BorderStyle::DotDotDash,
        PapBorderStyle::Triple => BorderStyle::Triple,
        PapBorderStyle::ThinThickSmallGap => BorderStyle::ThinThickSmall,
        PapBorderStyle::ThickThinSmallGap => BorderStyle::ThickThinSmall,
        PapBorderStyle::ThinThickThinSmallGap => BorderStyle::ThinThickThinSmall,
        PapBorderStyle::ThinThickMediumGap => BorderStyle::ThinThickMedium,
        PapBorderStyle::ThickThinMediumGap => BorderStyle::ThickThinMedium,
        PapBorderStyle::ThinThickThinMediumGap => BorderStyle::ThinThickThinMedium,
        PapBorderStyle::ThinThickLargeGap => BorderStyle::ThinThickLarge,
        PapBorderStyle::ThickThinLargeGap => BorderStyle::ThickThinLarge,
        PapBorderStyle::ThinThickThinLargeGap => BorderStyle::ThinThickThinLarge,
        PapBorderStyle::Wave => BorderStyle::Wave,
        PapBorderStyle::DoubleWave => BorderStyle::DoubleWave,
        PapBorderStyle::DashSmallGap => BorderStyle::DashSmallGap,
        PapBorderStyle::DashDotStroked => BorderStyle::DashDotStroked,
        PapBorderStyle::ThreeDEmboss => BorderStyle::ThreeDEmboss,
        PapBorderStyle::ThreeDEngrave => BorderStyle::ThreeDEngrave,
        PapBorderStyle::Outset => BorderStyle::Outset,
        PapBorderStyle::Inset => BorderStyle::Inset,
    };
    Some(Border {
        style,
        width: border.width,
        space: border.spacing,
        color: border.color.map(rgb),
        shadow: border.shadow,
    })
}

/// The model value of a table or cell border.
/// A line that is switched off.
pub(super) const NO_BORDER: Border = Border {
    style: BorderStyle::None,
    width: 0,
    space: 0,
    color: None,
    shadow: false,
};

pub(super) fn table_border(border: TapBorder) -> Option<Border> {
    let style = match border.border_type {
        BorderType::None => return None,
        BorderType::Single => BorderStyle::Single,
        // The code for a thin line.
        BorderType::Thick => BorderStyle::Hairline,
        BorderType::Double => BorderStyle::Double,
        BorderType::Dotted => BorderStyle::Dotted,
        BorderType::Dashed => BorderStyle::Dashed,
        BorderType::DotDash => BorderStyle::DotDash,
        BorderType::DotDotDash => BorderStyle::DotDotDash,
        BorderType::Triple => BorderStyle::Triple,
        BorderType::ThinThickSmall => BorderStyle::ThinThickSmall,
        BorderType::ThickThinSmall => BorderStyle::ThickThinSmall,
        BorderType::ThinThickThinSmall => BorderStyle::ThinThickThinSmall,
        BorderType::ThinThickMedium => BorderStyle::ThinThickMedium,
        BorderType::ThickThinMedium => BorderStyle::ThickThinMedium,
        BorderType::ThinThickThinMedium => BorderStyle::ThinThickThinMedium,
        BorderType::ThinThickLarge => BorderStyle::ThinThickLarge,
        BorderType::ThickThinLarge => BorderStyle::ThickThinLarge,
        BorderType::ThinThickThinLarge => BorderStyle::ThinThickThinLarge,
        BorderType::Wave => BorderStyle::Wave,
        BorderType::DoubleWave => BorderStyle::DoubleWave,
        BorderType::DashSmall => BorderStyle::DashSmallGap,
        BorderType::DashDotStroked => BorderStyle::DashDotStroked,
        BorderType::Emboss => BorderStyle::ThreeDEmboss,
        BorderType::Engrave => BorderStyle::ThreeDEngrave,
        BorderType::Outset => BorderStyle::Outset,
        BorderType::Inset => BorderStyle::Inset,
    };
    Some(Border {
        style,
        width: border.width,
        space: border.spacing,
        color: border.color.map(rgb),
        shadow: border.shadow,
    })
}

/// The model value of paragraph or cell shading.
pub(super) fn cell_shading(shading: CellShading) -> Shading {
    Shading {
        color: shading.foreground_color.map(rgb),
        fill: shading.background_color.map(rgb),
        pattern: ShadingPattern(shading.pattern as u8),
    }
}

/// The `ipat` code of a character shading pattern.
fn pattern_code(pattern: CharacterShadingPattern) -> u8 {
    use CharacterShadingPattern as P;
    const ORDER: [CharacterShadingPattern; 53] = [
        P::Clear,
        P::Solid,
        P::Percent5,
        P::Percent10,
        P::Percent20,
        P::Percent25,
        P::Percent30,
        P::Percent40,
        P::Percent50,
        P::Percent60,
        P::Percent70,
        P::Percent75,
        P::Percent80,
        P::Percent90,
        P::DarkHorizontal,
        P::DarkVertical,
        P::DarkForwardDiagonal,
        P::DarkBackwardDiagonal,
        P::DarkCross,
        P::DarkDiagonalCross,
        P::Horizontal,
        P::Vertical,
        P::ForwardDiagonal,
        P::BackwardDiagonal,
        P::Cross,
        P::DiagonalCross,
        P::Percent2_5,
        P::Percent7_5,
        P::Percent12_5,
        P::Percent15,
        P::Percent17_5,
        P::Percent22_5,
        P::Percent27_5,
        P::Percent32_5,
        P::Percent35,
        P::Percent37_5,
        P::Percent42_5,
        P::Percent45,
        P::Percent47_5,
        P::Percent52_5,
        P::Percent55,
        P::Percent57_5,
        P::Percent62_5,
        P::Percent65,
        P::Percent67_5,
        P::Percent72_5,
        P::Percent77_5,
        P::Percent82_5,
        P::Percent85,
        P::Percent87_5,
        P::Percent92_5,
        P::Percent95,
        P::Percent97_5,
    ];
    ORDER
        .iter()
        .position(|candidate| *candidate == pattern)
        .and_then(|index| u8::try_from(if index < 26 { index } else { index - 26 + 0x23 }).ok())
        .unwrap_or(0)
}
