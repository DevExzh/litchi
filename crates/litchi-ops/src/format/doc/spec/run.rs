//! Word underline names and the corresponding binary patterns.

use super::UNDERLINE;
use litchi_doc::parts::chp::UnderlineStyle as U;

static PATTERNS: &[U] = &[
    U::None,
    U::Single,
    U::WordsOnly,
    U::Double,
    U::Thick,
    U::Dotted,
    U::DottedHeavy,
    U::Dashed,
    U::DashedHeavy,
    U::DashLong,
    U::DashLongHeavy,
    U::DashDot,
    U::DashDotHeavy,
    U::DashDotDot,
    U::DashDotDotHeavy,
    U::Wavy,
    U::WavyHeavy,
    U::WavyDouble,
];

pub(crate) fn underline_style(name: &str) -> Option<U> {
    let i = UNDERLINE.values().iter().position(|&s| s == name)?;
    PATTERNS.get(i).copied()
}

pub(crate) fn underline_name(style: U) -> &'static str {
    let i = PATTERNS
        .iter()
        .position(|&v| v == style)
        .expect("every Kul has a Word token");
    UNDERLINE.values()[i]
}
