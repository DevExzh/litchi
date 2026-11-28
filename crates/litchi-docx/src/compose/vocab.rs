//! The WordprocessingML tokens of model values, both ways.

use crate::compose::model::{
    Alignment, BorderStyle, Highlight, NumberFormat, ShadingPattern, TabAlignment, TabLeader,
    Underline,
};

/// Looks a value up in a `(value, token)` table.
fn token<T: PartialEq + Copy>(table: &[(T, &'static str)], value: T) -> Option<&'static str> {
    table
        .iter()
        .find(|(candidate, _)| *candidate == value)
        .map(|(_, token)| *token)
}

/// Looks a token up in a `(value, token)` table.
fn value<T: Copy>(table: &[(T, &'static str)], token: &str) -> Option<T> {
    table
        .iter()
        .find(|(_, candidate)| *candidate == token)
        .map(|(value, _)| *value)
}

const UNDERLINES: &[(Underline, &str)] = &[
    (Underline::None, "none"),
    (Underline::Single, "single"),
    (Underline::Words, "words"),
    (Underline::Double, "double"),
    (Underline::Dotted, "dotted"),
    (Underline::Thick, "thick"),
    (Underline::Dash, "dash"),
    (Underline::DotDash, "dotDash"),
    (Underline::DotDotDash, "dotDotDash"),
    (Underline::Wave, "wave"),
    (Underline::DottedHeavy, "dottedHeavy"),
    (Underline::DashedHeavy, "dashedHeavy"),
    (Underline::DashDotHeavy, "dashDotHeavy"),
    (Underline::DashDotDotHeavy, "dashDotDotHeavy"),
    (Underline::WavyHeavy, "wavyHeavy"),
    (Underline::DashLong, "dashLong"),
    (Underline::WavyDouble, "wavyDouble"),
    (Underline::DashLongHeavy, "dashLongHeavy"),
];

pub(crate) fn underline(value: Underline) -> &'static str {
    token(UNDERLINES, value).unwrap_or("single")
}

pub(crate) fn parse_underline(token: &str) -> Option<Underline> {
    value(UNDERLINES, token)
}

const HIGHLIGHTS: &[(Highlight, &str)] = &[
    (Highlight::None, "none"),
    (Highlight::Black, "black"),
    (Highlight::Blue, "blue"),
    (Highlight::Cyan, "cyan"),
    (Highlight::Green, "green"),
    (Highlight::Magenta, "magenta"),
    (Highlight::Red, "red"),
    (Highlight::Yellow, "yellow"),
    (Highlight::White, "white"),
    (Highlight::DarkBlue, "darkBlue"),
    (Highlight::DarkCyan, "darkCyan"),
    (Highlight::DarkGreen, "darkGreen"),
    (Highlight::DarkMagenta, "darkMagenta"),
    (Highlight::DarkRed, "darkRed"),
    (Highlight::DarkYellow, "darkYellow"),
    (Highlight::DarkGray, "darkGray"),
    (Highlight::LightGray, "lightGray"),
];

pub(crate) fn highlight(value: Highlight) -> &'static str {
    token(HIGHLIGHTS, value).unwrap_or("none")
}

pub(crate) fn parse_highlight(token: &str) -> Option<Highlight> {
    value(HIGHLIGHTS, token)
}

const BORDERS: &[(BorderStyle, &str)] = &[
    (BorderStyle::None, "none"),
    (BorderStyle::Single, "single"),
    (BorderStyle::Thick, "thick"),
    (BorderStyle::Double, "double"),
    (BorderStyle::Hairline, "single"),
    (BorderStyle::Dotted, "dotted"),
    (BorderStyle::Dashed, "dashed"),
    (BorderStyle::DotDash, "dotDash"),
    (BorderStyle::DotDotDash, "dotDotDash"),
    (BorderStyle::Triple, "triple"),
    (BorderStyle::ThinThickSmall, "thinThickSmallGap"),
    (BorderStyle::ThickThinSmall, "thickThinSmallGap"),
    (BorderStyle::ThinThickThinSmall, "thinThickThinSmallGap"),
    (BorderStyle::ThinThickMedium, "thinThickMediumGap"),
    (BorderStyle::ThickThinMedium, "thickThinMediumGap"),
    (BorderStyle::ThinThickThinMedium, "thinThickThinMediumGap"),
    (BorderStyle::ThinThickLarge, "thinThickLargeGap"),
    (BorderStyle::ThickThinLarge, "thickThinLargeGap"),
    (BorderStyle::ThinThickThinLarge, "thinThickThinLargeGap"),
    (BorderStyle::Wave, "wave"),
    (BorderStyle::DoubleWave, "doubleWave"),
    (BorderStyle::DashSmallGap, "dashSmallGap"),
    (BorderStyle::DashDotStroked, "dashDotStroked"),
    (BorderStyle::ThreeDEmboss, "threeDEmboss"),
    (BorderStyle::ThreeDEngrave, "threeDEngrave"),
    (BorderStyle::Outset, "outset"),
    (BorderStyle::Inset, "inset"),
];

pub(crate) fn border(value: BorderStyle) -> &'static str {
    token(BORDERS, value).unwrap_or("single")
}

pub(crate) fn parse_border(token: &str) -> Option<BorderStyle> {
    match token {
        "nil" => Some(BorderStyle::None),
        _ => value(BORDERS, token),
    }
}

/// `ST_Shd` tokens by `ipat` code.
const SHADING: &[(u8, &str)] = &[
    (0, "clear"),
    (1, "solid"),
    (2, "pct5"),
    (3, "pct10"),
    (4, "pct20"),
    (5, "pct25"),
    (6, "pct30"),
    (7, "pct40"),
    (8, "pct50"),
    (9, "pct60"),
    (10, "pct70"),
    (11, "pct75"),
    (12, "pct80"),
    (13, "pct90"),
    (14, "horzStripe"),
    (15, "vertStripe"),
    (16, "reverseDiagStripe"),
    (17, "diagStripe"),
    (18, "horzCross"),
    (19, "diagCross"),
    (20, "thinHorzStripe"),
    (21, "thinVertStripe"),
    (22, "thinReverseDiagStripe"),
    (23, "thinDiagStripe"),
    (24, "thinHorzCross"),
    (25, "thinDiagCross"),
    (0x25, "pct12"),
    (0x26, "pct15"),
    (0x2B, "pct35"),
    (0x2C, "pct37"),
    (0x2E, "pct45"),
    (0x31, "pct55"),
    (0x33, "pct62"),
    (0x34, "pct65"),
    (0x39, "pct85"),
    (0x3A, "pct87"),
    (0x3C, "pct95"),
];

/// The `ST_Shd` token of a pattern, and whether it is exact. The DOC
/// percentages OOXML lacks (2.5%, 7.5%, ...) round to the nearest token.
pub(crate) fn shading(pattern: ShadingPattern) -> (&'static str, bool) {
    if let Some(token) = token(SHADING, pattern.0) {
        return (token, true);
    }
    let percent = |code: u8| -> Option<f32> {
        match code {
            2..=13 => Some(
                [5., 10., 20., 25., 30., 40., 50., 60., 70., 75., 80., 90.][usize::from(code - 2)],
            ),
            0x23..=0x3D => Some(2.5 * f32::from(code - 0x23 + 1)),
            _ => None,
        }
    };
    let Some(wanted) = percent(pattern.0) else {
        return ("clear", false);
    };
    let nearest = SHADING
        .iter()
        .filter_map(|(code, token)| percent(*code).map(|p| ((p - wanted).abs(), *token)))
        .min_by(|a, b| a.0.total_cmp(&b.0))
        .map_or("clear", |(_, token)| token);
    (nearest, false)
}

pub(crate) fn parse_shading(token: &str) -> Option<ShadingPattern> {
    match token {
        "nil" => Some(ShadingPattern(0)),
        _ => value(SHADING, token).map(ShadingPattern),
    }
}

/// `ST_NumberFormat` tokens by DOC `nfc` code.
const NUMBER_FORMATS: &[(u8, &str)] = &[
    (0, "decimal"),
    (1, "upperRoman"),
    (2, "lowerRoman"),
    (3, "upperLetter"),
    (4, "lowerLetter"),
    (5, "ordinal"),
    (6, "cardinalText"),
    (7, "ordinalText"),
    (8, "hex"),
    (9, "chicago"),
    (10, "ideographDigital"),
    (11, "japaneseCounting"),
    (12, "aiueo"),
    (13, "iroha"),
    (14, "decimalFullWidth"),
    (15, "decimalHalfWidth"),
    (16, "japaneseLegal"),
    (17, "japaneseDigitalTenThousand"),
    (18, "decimalEnclosedCircle"),
    (19, "decimalFullWidth2"),
    (20, "aiueoFullWidth"),
    (21, "irohaFullWidth"),
    (22, "decimalZero"),
    (23, "bullet"),
    (24, "ganada"),
    (25, "chosung"),
    (26, "decimalEnclosedFullstop"),
    (27, "decimalEnclosedParen"),
    (28, "decimalEnclosedCircleChinese"),
    (29, "ideographEnclosedCircle"),
    (30, "ideographTraditional"),
    (31, "ideographZodiac"),
    (32, "ideographZodiacTraditional"),
    (33, "taiwaneseCounting"),
    (34, "ideographLegalTraditional"),
    (35, "taiwaneseCountingThousand"),
    (36, "taiwaneseDigital"),
    (37, "chineseCounting"),
    (38, "chineseLegalSimplified"),
    (39, "chineseCountingThousand"),
    (41, "koreanDigital"),
    (42, "koreanCounting"),
    (43, "koreanLegal"),
    (44, "koreanDigital2"),
    (45, "hebrew1"),
    (46, "arabicAlpha"),
    (47, "hebrew2"),
    (48, "arabicAbjad"),
    (49, "hindiVowels"),
    (50, "hindiConsonants"),
    (51, "hindiNumbers"),
    (52, "hindiCounting"),
    (53, "thaiLetters"),
    (54, "thaiNumbers"),
    (55, "thaiCounting"),
    (56, "vietnameseCounting"),
    (57, "numberInDash"),
    (58, "russianLower"),
    (59, "russianUpper"),
    (255, "none"),
];

/// The `ST_NumberFormat` token of a format, and whether it is exact.
pub(crate) fn number_format(format: NumberFormat) -> (&'static str, bool) {
    token(NUMBER_FORMATS, format.0).map_or(("decimal", false), |token| (token, true))
}

pub(crate) fn parse_number_format(token: &str) -> Option<NumberFormat> {
    value(NUMBER_FORMATS, token).map(NumberFormat)
}

const ALIGNMENTS: &[(Alignment, &str)] = &[
    (Alignment::Left, "left"),
    (Alignment::Center, "center"),
    (Alignment::Right, "right"),
    (Alignment::Justify, "both"),
    (Alignment::Distribute, "distribute"),
    (Alignment::JustifyLow, "lowKashida"),
    (Alignment::JustifyMedium, "mediumKashida"),
    (Alignment::JustifyHigh, "highKashida"),
    (Alignment::ThaiDistribute, "thaiDistribute"),
];

pub(crate) fn alignment(value: Alignment) -> &'static str {
    token(ALIGNMENTS, value).unwrap_or("left")
}

pub(crate) fn parse_alignment(token: &str) -> Option<Alignment> {
    match token {
        "start" => Some(Alignment::Left),
        "end" => Some(Alignment::Right),
        _ => value(ALIGNMENTS, token),
    }
}

const TAB_ALIGNMENTS: &[(TabAlignment, &str)] = &[
    (TabAlignment::Left, "left"),
    (TabAlignment::Center, "center"),
    (TabAlignment::Right, "right"),
    (TabAlignment::Decimal, "decimal"),
    (TabAlignment::Bar, "bar"),
    (TabAlignment::Clear, "clear"),
];

pub(crate) fn tab_alignment(value: TabAlignment) -> &'static str {
    token(TAB_ALIGNMENTS, value).unwrap_or("left")
}

const TAB_LEADERS: &[(TabLeader, &str)] = &[
    (TabLeader::None, "none"),
    (TabLeader::Dot, "dot"),
    (TabLeader::Hyphen, "hyphen"),
    (TabLeader::Underscore, "underscore"),
    (TabLeader::Heavy, "heavy"),
    (TabLeader::MiddleDot, "middleDot"),
];

pub(crate) fn tab_leader(value: TabLeader) -> &'static str {
    token(TAB_LEADERS, value).unwrap_or("none")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shading_rounds_missing_percentages() {
        assert_eq!(shading(ShadingPattern(0x25)), ("pct12", true));
        assert!(!shading(ShadingPattern(0x23)).1);
        assert_eq!(parse_shading("pct12"), Some(ShadingPattern(0x25)));
    }

    #[test]
    fn number_formats_round_trip() {
        assert_eq!(number_format(NumberFormat(23)), ("bullet", true));
        assert_eq!(parse_number_format("russianUpper"), Some(NumberFormat(59)));
        assert!(!number_format(NumberFormat(40)).1);
    }
}
