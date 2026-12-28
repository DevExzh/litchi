//! Shared Word property spellings.

pub(crate) mod numbering;

/// Binary Word shading codes that have an exact ST_Shd spelling.
pub(super) static SHADING_PATTERNS: &[(i64, &str)] = &[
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
    (0x2b, "pct35"),
    (0x2c, "pct37"),
    (0x2e, "pct45"),
    (0x31, "pct55"),
    (0x33, "pct62"),
    (0x34, "pct65"),
    (0x39, "pct85"),
    (0x3a, "pct87"),
    (0x3c, "pct95"),
];

// ECMA-376 Part 1 §17.18.59. The last spelling is the OfficeCLI
// page-only alias for japaneseDigitalTenThousand.
pub(super) static NUMBER_FORMATS: &[&str] = &[
    "decimal",
    "upperRoman",
    "lowerRoman",
    "upperLetter",
    "lowerLetter",
    "ordinal",
    "cardinalText",
    "ordinalText",
    "hex",
    "chicago",
    "ideographDigital",
    "japaneseCounting",
    "aiueo",
    "iroha",
    "decimalFullWidth",
    "decimalHalfWidth",
    "japaneseLegal",
    "japaneseDigitalTenThousand",
    "decimalEnclosedCircle",
    "decimalFullWidth2",
    "aiueoFullWidth",
    "irohaFullWidth",
    "decimalZero",
    "bullet",
    "ganada",
    "chosung",
    "decimalEnclosedFullstop",
    "decimalEnclosedParen",
    "decimalEnclosedCircleChinese",
    "ideographEnclosedCircle",
    "ideographTraditional",
    "ideographZodiac",
    "ideographZodiacTraditional",
    "taiwaneseCounting",
    "ideographLegalTraditional",
    "taiwaneseCountingThousand",
    "taiwaneseDigital",
    "chineseCounting",
    "chineseLegalSimplified",
    "chineseCountingThousand",
    "koreanDigital",
    "koreanCounting",
    "koreanLegal",
    "koreanDigital2",
    "vietnameseCounting",
    "russianLower",
    "russianUpper",
    "none",
    "numberInDash",
    "hebrew1",
    "hebrew2",
    "arabicAlpha",
    "arabicAbjad",
    "hindiVowels",
    "hindiConsonants",
    "hindiNumbers",
    "hindiCounting",
    "thaiLetters",
    "thaiNumbers",
    "thaiCounting",
    "bahtText",
    "dollarText",
    "custom",
    "japaneseDigitalTen",
];

use crate::value::Tokens;
pub(super) static BORDERS: Tokens = Tokens::new("borders", &["box", "none"], &[]);
pub(super) static BORDER_OFFSET: Tokens = Tokens::new("border offset", &["page", "text"], &[]);
pub(super) static BORDER_ORDER: Tokens = Tokens::new("border order", &["front", "back"], &[]);
pub(super) static BORDER_DISPLAY: Tokens = Tokens::new(
    "border display",
    &["allPages", "firstPage", "notFirstPage"],
    &[],
);
pub(super) static NOTE_RESTART: Tokens =
    Tokens::new("note restart", &["continuous", "eachSect", "eachPage"], &[]);
pub(super) static END_POSITION: Tokens = Tokens::new("end position", &["sectEnd", "docEnd"], &[]);
pub(super) static GRID: Tokens = Tokens::new(
    "grid",
    &["default", "lines", "linesAndChars", "snapToChars"],
    &[],
);

/// Run `underline`: `ST_Underline`.
pub(crate) static UNDERLINE: Tokens = Tokens::new(
    "underline",
    &[
        "none",
        "single",
        "words",
        "double",
        "thick",
        "dotted",
        "dottedHeavy",
        "dash",
        "dashedHeavy",
        "dashLong",
        "dashLongHeavy",
        "dotDash",
        "dashDotHeavy",
        "dotDotDash",
        "dashDotDotHeavy",
        "wave",
        "wavyHeavy",
        "wavyDouble",
    ],
    // The spellings OfficeCLI also takes.
    &[
        ("0", 0),
        ("1", 1),
        ("dashdot", 11),
        ("dashdotdot", 13),
        ("dashed", 7),
        ("dashheavy", 8),
        ("dotdashheavy", 12),
        ("dotdotdashheavy", 14),
        ("dotted-heavy", 6),
        ("dotted_heavy", 6),
        ("doublewave", 17),
        ("false", 0),
        ("longdash", 9),
        ("longdashheavy", 10),
        ("true", 1),
        ("wavedouble", 17),
        ("waveheavy", 16),
        ("wavy", 15),
        ("word", 2),
    ],
);

/// `font.hint`: `w:rFonts/@w:hint`.
pub(crate) static FONT_HINT: Tokens = Tokens::new("font hint", &["default", "eastAsia", "cs"], &[]);

pub(crate) static EMPHASIS: Tokens = Tokens::new(
    "emphasis",
    &["none", "dot", "comma", "circle", "underDot"],
    &[],
);

/// Parse a table width percentage in fiftieths, without rounding.
pub(super) fn table_percent(percent: &str) -> Option<u32> {
    let (whole, fraction) = match percent.split_once('.') {
        Some((_, "")) => return None,
        Some(parts) => parts,
        None => (percent, ""),
    };
    let whole = whole.parse::<u32>().ok()?;
    let hundredths = match fraction.trim_end_matches('0').as_bytes() {
        [] => 0,
        [a] if a.is_ascii_digit() => (a - b'0') * 10,
        [a, b] if a.is_ascii_digit() && b.is_ascii_digit() => (a - b'0') * 10 + (b - b'0'),
        _ => return None,
    };
    if hundredths % 2 != 0 {
        return None;
    }
    let units = whole
        .checked_mul(50)?
        .checked_add(u32::from(hundredths / 2))?;
    Some(units)
}
