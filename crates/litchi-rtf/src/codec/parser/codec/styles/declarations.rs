use super::{ColorRef, ControlWord};

// RTF 1.9.1, Style Sheet. Keep the presence of each property even
// when its control explicitly sets the parser's initial value.
pub(super) fn style_declaration(control: &ControlWord<'_>) -> u32 {
    use crate::style::Property as P;
    use ControlWord as C;
    const PARAGRAPH: u32 = P::Alignment.bit()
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
        | P::AutoAfter.bit();
    match control {
        C::Pard => PARAGRAPH,
        C::Plain => !PARAGRAPH,
        C::LeftAlign | C::Center | C::RightAlign | C::Justify => P::Alignment.bit(),
        C::SpaceBefore(_) => P::SpaceBefore.bit(),
        C::SpaceAfter(_) => P::SpaceAfter.bit(),
        C::LeftIndent(_) => P::LeftIndent.bit(),
        C::RightIndent(_) => P::RightIndent.bit(),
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
        C::KeepTogether => P::KeepTogether.bit(),
        C::KeepNext => P::KeepNext.bit(),
        C::PageBreakBefore(_) => P::PageBreakBefore.bit(),
        C::WidowControl | C::NoWidowControl(_) => P::WidowControl.bit(),
        C::OutlineLevel(_) => P::OutlineLevel.bit(),
        C::FontNumber(_) => P::Font.bit(),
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
