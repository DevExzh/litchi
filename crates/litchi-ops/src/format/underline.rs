//! Underline spellings shared by Word formats.

use crate::value::Tokens;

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
