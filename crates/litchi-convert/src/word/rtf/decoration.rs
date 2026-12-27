//! RTF controls of borders and shading, read and written.

use super::format::rgb;
use crate::word::model::{Border, BorderStyle, Shading, ShadingPattern};
use litchi_rtf::raw as r;

/// Border styles with their control words.
const BORDERS: &[(BorderStyle, r::BorderStyle, &str)] = {
    use BorderStyle as B;
    use r::BorderStyle as R;
    &[
        (B::Single, R::Single, "brdrs"),
        (B::Thick, R::Thick, "brdrth"),
        (B::Double, R::Double, "brdrdb"),
        (B::Dotted, R::Dotted, "brdrdot"),
        (B::Dashed, R::Dashed, "brdrdash"),
        (B::DashSmallGap, R::DashSmallGap, "brdrdashsm"),
        (B::DotDash, R::DotDash, "brdrdashd"),
        (B::DotDotDash, R::DotDotDash, "brdrdashdd"),
        (B::Triple, R::Triple, "brdrtriple"),
        (B::Hairline, R::Hairline, "brdrhair"),
        (B::Wave, R::Wavy, "brdrwavy"),
        (B::DoubleWave, R::WavyDouble, "brdrwavydb"),
        (B::Outset, R::Outset, "brdroutset"),
        (B::Inset, R::Inset, "brdrinset"),
        (B::ThinThickSmall, R::ThinThickSmall, "brdrtnthsg"),
        (B::ThickThinSmall, R::ThickThinSmall, "brdrthtnsg"),
        (B::ThinThickThinSmall, R::ThinThickThinSmall, "brdrtnthtnsg"),
        (B::ThinThickMedium, R::ThinThickMedium, "brdrtnthmg"),
        (B::ThickThinMedium, R::ThickThinMedium, "brdrthtnmg"),
        (
            B::ThinThickThinMedium,
            R::ThinThickThinMedium,
            "brdrtnthtnmg",
        ),
        (B::ThinThickLarge, R::ThinThickLarge, "brdrtnthlg"),
        (B::ThickThinLarge, R::ThickThinLarge, "brdrthtnlg"),
        (B::ThinThickThinLarge, R::ThinThickThinLarge, "brdrtnthtnlg"),
        (B::ThreeDEmboss, R::Embossed, "brdremboss"),
        (B::ThreeDEngrave, R::Engraved, "brdrengrave"),
        (B::DashDotStroked, R::Striped, "brdrdashdotstr"),
    ]
};

/// The widest line `\brdrw` takes, in twips.
pub(super) const MAX_BORDER_WIDTH: i32 = 75;

/// The control word of a border style.
pub(super) fn border_control(style: BorderStyle) -> &'static str {
    BORDERS
        .iter()
        .find_map(|&(kind, _, control)| (kind == style).then_some(control))
        .unwrap_or("brdrnone")
}

pub(super) fn is_border_style(control: &str) -> bool {
    BORDERS.iter().any(|&(_, _, name)| name == control)
}

/// A border. `None` if the source draws none.
pub(super) fn border(source: &r::Border, raw: &r::Tree<'_>) -> Option<Border> {
    let style = BORDERS
        .iter()
        .find_map(|&(style, kind, _)| (kind == source.style).then_some(style))?;
    Some(Border {
        style,
        width: ((source.width.max(0).saturating_mul(8) + 10) / 20).min(255) as u8,
        space: (source.space.max(0) / 20).min(31) as u8,
        color: rgb(raw, source.color_ref),
        shadow: source.shadow,
    })
}

/// The border around text, if the source draws one.
pub(super) fn text_border(source: &r::CharacterBorder, raw: &r::Tree<'_>) -> Option<Border> {
    use BorderStyle as B;
    use r::CharacterBorderStyle as R;
    let style = match source.style {
        R::None => return None,
        R::Single => B::Single,
        R::Thick => B::Thick,
        R::Dotted => B::Dotted,
        R::Dashed => B::Dashed,
        R::DashSmallGap => B::DashSmallGap,
        R::DotDash => B::DotDash,
        R::DotDotDash => B::DotDotDash,
        R::Double => B::Double,
        R::Triple => B::Triple,
        R::ThinThickSmallGap => B::ThinThickSmall,
        R::ThickThinSmallGap => B::ThickThinSmall,
        R::ThinThickThinSmallGap => B::ThinThickThinSmall,
        R::ThinThickMediumGap => B::ThinThickMedium,
        R::ThickThinMediumGap => B::ThickThinMedium,
        R::ThinThickThinMediumGap => B::ThinThickThinMedium,
        R::ThinThickLargeGap => B::ThinThickLarge,
        R::ThickThinLargeGap => B::ThickThinLarge,
        R::ThinThickThinLargeGap => B::ThinThickThinLarge,
        R::Wavy => B::Wave,
        R::DoubleWavy => B::DoubleWave,
        R::Striped => B::DashDotStroked,
        R::Embossed => B::ThreeDEmboss,
        R::Engraved => B::ThreeDEngrave,
        R::Outset => B::Outset,
        R::Inset => B::Inset,
        R::Hairline => B::Hairline,
    };
    Some(Border {
        style,
        width: ((u32::from(source.width) * 8 + 10) / 20).min(255) as u8,
        space: (source.space / 20).min(31) as u8,
        color: rgb(raw, source.color_ref),
        shadow: source.shadow,
    })
}

/// A cell border: an explicit "no border" hides the one of the table.
pub(super) fn cell_border(source: &r::Border, raw: &r::Tree<'_>) -> Option<Border> {
    border(source, raw).or(Some(NO_BORDER))
}

/// A line that is switched off.
pub(super) const NO_BORDER: Border = Border {
    style: BorderStyle::None,
    width: 0,
    space: 0,
    color: None,
    shadow: false,
};

/// Line patterns with the ending of their control word, as in `\bghoriz`,
/// `\chbghoriz` and `\clbghoriz`.
const PATTERNS: &[(u8, r::ShadingPattern, &str)] = {
    use r::ShadingPattern as P;
    &[
        (14, P::DarkHorizontal, "dkhoriz"),
        (15, P::DarkVertical, "dkvert"),
        (16, P::DarkForwardDiagonal, "dkfdiag"),
        (17, P::DarkBackwardDiagonal, "dkbdiag"),
        (18, P::DarkCross, "dkcross"),
        (19, P::DarkDiagonalCross, "dkdcross"),
        (20, P::Horizontal, "horiz"),
        (21, P::Vertical, "vert"),
        (22, P::ForwardDiagonal, "fdiag"),
        (23, P::BackwardDiagonal, "bdiag"),
        (24, P::Cross, "cross"),
        (25, P::DiagonalCross, "dcross"),
    ]
};

/// The percentages of pattern codes 2 to 13, in hundredths.
const PERCENTS: [u16; 12] = [
    500, 1000, 2000, 2500, 3000, 4000, 5000, 6000, 7000, 7500, 8000, 9000,
];

/// How a shading pattern is written.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Pattern {
    /// The background alone.
    Clear,
    /// The foreground covers this many hundredths of a percent.
    Amount(u16),
    /// The ending of a pattern control.
    Lines(&'static str),
}

pub(super) fn pattern(pattern: ShadingPattern) -> Pattern {
    let code = pattern.0;
    match code {
        2..=13 => Pattern::Amount(PERCENTS[usize::from(code - 2)]),
        0x23..=0x3d => Pattern::Amount(250 * u16::from(code - 0x22)),
        _ => PATTERNS
            .iter()
            .find_map(|&(kind, _, name)| (kind == code).then_some(Pattern::Lines(name)))
            .unwrap_or(Pattern::Clear),
    }
}

fn pattern_code(amount: Option<u16>, pattern: Option<r::ShadingPattern>) -> ShadingPattern {
    if let Some(code) = PATTERNS
        .iter()
        .find_map(|&(code, kind, _)| (Some(kind) == pattern).then_some(code))
    {
        return ShadingPattern(code);
    }
    let amount = match amount {
        Some(amount) => amount,
        None if pattern == Some(r::ShadingPattern::Solid) => 10_000,
        None => 0,
    };
    ShadingPattern(match amount {
        0 => 0,
        10_000.. => 1,
        _ => match PERCENTS.iter().position(|&percent| percent == amount) {
            Some(index) => index as u8 + 2,
            // The other codes are 2.5% apart, from 2.5% to 97.5%.
            None => 0x22 + ((amount + 125) / 250).clamp(1, 39) as u8,
        },
    })
}

/// Shading from its RTF components.
pub(super) fn shading(
    raw: &r::Tree<'_>,
    amount: Option<u16>,
    pattern: Option<r::ShadingPattern>,
    foreground: Option<u16>,
    background: Option<u16>,
) -> Option<Shading> {
    let pattern = pattern_code(amount, pattern);
    let fill = background.and_then(|id| rgb(raw, id));
    let color = foreground
        .filter(|_| pattern.0 != 0)
        .and_then(|id| rgb(raw, id));
    (background.is_some() || pattern.0 != 0).then_some(Shading {
        color,
        fill,
        pattern,
    })
}
