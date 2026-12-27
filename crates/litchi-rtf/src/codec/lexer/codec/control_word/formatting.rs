//! Character formatting of lexed control words.

use super::ControlWord;

impl ControlWord<'_> {
    /// Character properties that make the generic content dispatcher
    /// flush the buffered text before applying the control.
    pub(crate) const fn changes_buffered_run(&self) -> bool {
        matches!(
            self,
            Self::Bold(_)
                | Self::Italic(_)
                | Self::FontSize(_)
                | Self::ColorForeground(_)
                | Self::Highlight(_)
                | Self::UnderlineColor(_)
                | Self::CharacterShading(_)
                | Self::CharacterBackgroundPattern(_)
                | Self::CharacterForegroundPattern(_)
                | Self::CharacterShadingPattern(..)
                | Self::CharacterBorder(_)
                | Self::Shadow(_)
                | Self::Emboss(_)
                | Self::Imprint(_)
                | Self::NoProof(_)
                | Self::CharacterStyle(_)
                | Self::CharScale(_)
                | Self::CharSpacing(_)
                | Self::CharSpacingTwips(_)
                | Self::Kerning(_)
                | Self::LeftToRightCharacter
                | Self::RightToLeftCharacter
                | Self::Language(_)
                | Self::LanguageEastAsian(_)
                | Self::LanguageNoProof(_)
                | Self::LanguageEastAsianNoProof(_)
                | Self::LowAnsiCharacter(_)
                | Self::HighAnsiCharacter(_)
                | Self::DoubleByteCharacter(_)
                | Self::FontComplexScript(_)
                | Self::AssociatedFontNumber(_)
                | Self::AssociatedFontSize(_)
                | Self::AssociatedBold(_)
                | Self::AssociatedItalic(_)
                | Self::AssociatedLanguage(_)
                | Self::Underline(_)
                | Self::UnderlineNone
                | Self::UnderlineDouble
                | Self::UnderlineDotted
                | Self::UnderlineDashed
                | Self::UnderlineDashDot
                | Self::UnderlineDashDotDot
                | Self::UnderlineWords
                | Self::UnderlineThick
                | Self::UnderlineWave
                | Self::UnderlineHairline
                | Self::UnderlineThickDotted
                | Self::UnderlineThickDashed
                | Self::UnderlineThickDashDot
                | Self::UnderlineThickDashDotDot
                | Self::UnderlineThickLongDash
                | Self::UnderlineLongDash
                | Self::UnderlineHeavyWave
                | Self::UnderlineDoubleWave
                | Self::Strike(_)
                | Self::DoubleStrike(_)
                | Self::Hidden(_)
                | Self::AllCaps(_)
                | Self::SmallCaps(_)
                | Self::Superscript(_)
                | Self::Subscript(_)
                | Self::NoSuperSub(_)
                | Self::BaselineUp(_)
                | Self::BaselineDown(_)
                | Self::AssociatedBaselineUp(_)
                | Self::AssociatedBaselineDown(_)
                | Self::Outline(_)
        )
    }

    /// Include controls dispatched separately from the buffered text and
    /// character properties which need not split a run in the reader.
    pub(crate) const fn is_character_formatting(&self) -> bool {
        self.changes_buffered_run()
            || matches!(
                self,
                Self::Plain
                    | Self::FontNumber(_)
                    | Self::ColorBackground(_)
                    | Self::CharacterGrid(_)
                    | Self::AnimatedText(_)
                    | Self::FitText(_)
                    | Self::EmphasisMark(..)
                    | Self::AssociatedAllCaps(_)
                    | Self::AssociatedColor(_)
                    | Self::AssociatedExpansion(_)
                    | Self::AssociatedOutline(_)
                    | Self::AssociatedSmallCaps(_)
                    | Self::AssociatedShadow(_)
                    | Self::AssociatedStrike(_)
                    | Self::AssociatedUnderline(_)
                    | Self::AssociatedUnderlineDotted(_)
                    | Self::AssociatedUnderlineDouble(_)
                    | Self::AssociatedUnderlineNone(_)
                    | Self::AssociatedUnderlineWords(_)
                    | Self::InsertRsid(_)
                    | Self::CharStyleRsid(_)
                    | Self::UnicodeSkip(_)
            )
    }
}
