use super::{ColorRef, ControlWord, Parser};

// RTF 1.9.1, Style Sheet. Keep the presence of each property even
// when its control explicitly sets the parser's initial value.
pub(super) fn style_declaration(
    control: &ControlWord<'_>,
    selector: Option<crate::CharacterType>,
) -> u64 {
    use crate::style::Property as P;
    use ControlWord as C;
    const PARAGRAPH: u64 = P::Alignment.bit()
        | P::SpaceBefore.bit()
        | P::SpaceAfter.bit()
        | P::KeepTogether.bit()
        | P::KeepNext.bit()
        | P::PageBreakBefore.bit()
        | P::WidowControl.bit()
        | P::OutlineLevel.bit()
        | P::LeftIndent.bit()
        | P::RightIndent.bit()
        | P::FirstLineIndent.bit()
        | P::LineSpacing.bit()
        | P::LineMultiple.bit()
        | P::Direction.bit()
        | P::Shading.bit()
        | P::Borders.bit()
        | P::Tabs.bit()
        | P::AutoBefore.bit()
        | P::AutoAfter.bit()
        | P::ListOverride.bit()
        | P::ListLevel.bit()
        | P::Contextual.bit();
    use crate::CharacterType as T;
    let font = match selector {
        Some(T::LowAnsi) => P::AsciiFont,
        Some(T::HighAnsi) => P::HighAnsiFont,
        Some(T::DoubleByte) => P::EastAsianFont,
        None => P::ComplexFont,
    };
    match control {
        C::Pard => PARAGRAPH,
        C::Plain => !PARAGRAPH,
        C::LeftAlign | C::Center | C::RightAlign | C::Justify => P::Alignment.bit(),
        C::SpaceBefore(_) => P::SpaceBefore.bit(),
        C::SpaceAfter(_) => P::SpaceAfter.bit(),
        C::LeftIndent(_) | C::LogicalLeftIndent(_) => P::LeftIndent.bit(),
        C::RightIndent(_) | C::LogicalRightIndent(_) => P::RightIndent.bit(),
        C::FirstLineIndent(_) => P::FirstLineIndent.bit(),
        C::SpaceBetween(_) => P::LineSpacing.bit(),
        C::LineMultiple(_) => P::LineMultiple.bit(),
        C::LeftToRightParagraph | C::RightToLeftParagraph => P::Direction.bit(),
        C::Shading(_)
        | C::BackgroundPattern(_)
        | C::ForegroundPattern(_)
        | C::ParagraphShadingPattern(..) => P::Shading.bit(),
        C::BorderTop
        | C::BorderLeft
        | C::BorderRight
        | C::BorderBottom
        | C::BorderBox
        | C::BorderBar
        | C::BorderBetween => P::Borders.bit(),
        C::TabPosition(_) | C::TabBar(_) => P::Tabs.bit(),
        C::SpaceBeforeAuto(_) => P::AutoBefore.bit(),
        C::SpaceAfterAuto(_) => P::AutoAfter.bit(),
        C::KeepTogether(_) => P::KeepTogether.bit(),
        C::KeepNext(_) => P::KeepNext.bit(),
        C::PageBreakBefore(_) => P::PageBreakBefore.bit(),
        C::WidowControl | C::NoWidowControl(_) => P::WidowControl.bit(),
        C::OutlineLevel(_) => P::OutlineLevel.bit(),
        C::FontNumber(_) => P::Font.bit() | if selector.is_some() { font.bit() } else { 0 },
        C::AssociatedFontNumber(_) => font.bit(),
        C::AssociatedFontSize(_) => P::ComplexSize.bit(),
        C::AssociatedBold(_) => P::ComplexBold.bit(),
        C::AssociatedItalic(_) => P::ComplexItalic.bit(),
        C::Kerning(_) => P::Kerning.bit(),
        C::Language(_) => P::Language.bit(),
        C::LanguageEastAsian(_) => P::EastAsianLanguage.bit(),
        C::AssociatedLanguage(_) => P::ComplexLanguage.bit(),
        C::LanguageNoProof(_) => P::ProofLanguage.bit(),
        C::LanguageEastAsianNoProof(_) => P::EastAsianProofLanguage.bit(),
        C::ContextualSpacing(_) => P::Contextual.bit(),
        C::Outline(_) => P::Outline.bit(),
        C::Shadow(_) => P::Shadow.bit(),
        C::Emboss(_) => P::Emboss.bit(),
        C::Imprint(_) => P::Imprint.bit(),
        C::Highlight(_) => P::Highlight.bit(),
        C::UnderlineColor(_) => P::UnderlineColor.bit(),
        C::CharacterBackgroundPattern(_) => P::RunFill.bit(),
        C::LeftToRightCharacter | C::RightToLeftCharacter => P::RunDirection.bit(),
        C::NoProof(_) => P::NoProof.bit(),
        C::ListOverrideIndex(_) => P::ListOverride.bit(),
        C::ListLevelIndex(0..=8) => P::ListLevel.bit(),
        C::FontSize(_) => P::Size.bit(),
        C::Bold(_) => P::Bold.bit(),
        C::Italic(_) => P::Italic.bit(),
        C::Underline(_)
        | C::UnderlineNone
        | C::UnderlineDouble
        | C::UnderlineDotted
        | C::UnderlineDashed
        | C::UnderlineDashDot
        | C::UnderlineDashDotDot
        | C::UnderlineWords
        | C::UnderlineThick
        | C::UnderlineWave
        | C::UnderlineHairline
        | C::UnderlineThickDotted
        | C::UnderlineThickDashed
        | C::UnderlineThickDashDot
        | C::UnderlineThickDashDotDot
        | C::UnderlineThickLongDash
        | C::UnderlineLongDash
        | C::UnderlineHeavyWave
        | C::UnderlineDoubleWave => P::Underline.bit(),
        C::Strike(_) => P::Strike.bit(),
        C::DoubleStrike(_) => P::DoubleStrike.bit(),
        C::AllCaps(_) => P::Caps.bit(),
        C::SmallCaps(_) => P::SmallCaps.bit(),
        C::Hidden(_) => P::Hidden.bit(),
        C::Superscript(_)
        | C::Subscript(_)
        | C::NoSuperSub(_)
        | C::BaselineUp(_)
        | C::BaselineDown(_) => P::Baseline.bit(),
        C::CharSpacing(_) | C::CharSpacingTwips(_) => P::Expansion.bit(),
        C::ColorForeground(value) if ColorRef::try_from(*value).is_ok() => P::Color.bit(),
        _ => 0,
    }
}

// Word writes paragraph properties followed by the complete run format,
// including logical indents and the character grid even on Normal. Other
// producers can write sparse deltas. A generator name is optional in RTF.
pub(super) fn complete(mask: u64, state: &super::State) -> bool {
    use crate::style::Property as P;
    const BASE: u64 = P::Alignment.bit() | P::WidowControl.bit() | P::Size.bit();
    mask & BASE == BASE
        && state.paragraph.logical_indentation.start.is_some()
        && state.paragraph.logical_indentation.end.is_some()
        && state.formatting.character_grid.is_some()
}

// Formatting which cannot be written as direct controls alongside the style.
pub(super) fn unsupported(
    control: &ControlWord<'_>,
    check_runs: &mut bool,
) -> Option<&'static str> {
    match control {
        // The two selectors are the state after a paragraph reset. Word
        // also emits automatic spacing and grid adjustment explicitly.
        ControlWord::LowAnsiCharacter(_)
        | ControlWord::HighAnsiCharacter(_)
        | ControlWord::DoubleByteCharacter(_)
        | ControlWord::WrapDefault(_)
        | ControlWord::FontAlignAuto(_)
        | ControlWord::AutoSpaceAlphabetic(None | Some(1))
        | ControlWord::AutoSpaceNumbers(None | Some(1))
        | ControlWord::AdjustRightIndent(None | Some(1))
        | ControlWord::ContextualSpacing(_) => None,
        ControlWord::LeftToRightCharacter
        | ControlWord::RightToLeftCharacter
        | ControlWord::FontComplexScript(_)
        | ControlWord::CharacterGrid(_) => {
            *check_runs = true;
            None
        },
        ControlWord::UnderlineColor(_) => Some("underline color (\\ulc)"),
        ControlWord::CharScale(_) => Some("character scale (\\charscalex)"),
        ControlWord::ListOverrideIndex(_) => Some("list override (\\ls)"),
        ControlWord::ListLevelIndex(_) => Some("list level (\\ilvl)"),
        ControlWord::Outline(_) => Some("outline (\\outl)"),
        ControlWord::FitText(_) => Some(r"fit text (\fittext)"),
        ControlWord::ParagraphNoAutoTabIndent(_) => Some("automatic tab indent"),
        ControlWord::ParagraphNoLineNumbering(_) => Some("line numbering"),
        ControlWord::Unknown(name, _) => Some(match *name {
            "qd" | "qt" | "qk" | "qnatural" => "paragraph alignment",
            "collapsed" => "collapsed outline",
            "level" => "outline level",
            "spv" => "style visibility",
            "subdocument" => "subdocument",
            _ => "unrecognized style control",
        }),
        ControlWord::CharacterBorder(_) => Some("character border"),
        ControlWord::CharacterShading(_)
        | ControlWord::CharacterShadingPattern(..)
        | ControlWord::CharacterBackgroundPattern(_)
        | ControlWord::CharacterForegroundPattern(_) => Some("character shading"),
        ControlWord::BaselineUp(_) | ControlWord::BaselineDown(_) => Some("baseline offset"),
        _ => Parser::default_character_property_key(control)
            .or_else(|| Parser::default_paragraph_property_key(control)),
    }
}
