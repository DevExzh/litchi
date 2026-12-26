//! The colours of the highlights that Word names.

use litchi_core::RGBColor;

use crate::word::model::Highlight;

const HIGHLIGHTS: &[(Highlight, RGBColor)] = &[
    (Highlight::Black, RGBColor::new(0, 0, 0)),
    (Highlight::Blue, RGBColor::new(0, 0, 255)),
    (Highlight::Cyan, RGBColor::new(0, 255, 255)),
    (Highlight::Green, RGBColor::new(0, 255, 0)),
    (Highlight::Magenta, RGBColor::new(255, 0, 255)),
    (Highlight::Red, RGBColor::new(255, 0, 0)),
    (Highlight::Yellow, RGBColor::new(255, 255, 0)),
    (Highlight::White, RGBColor::new(255, 255, 255)),
    (Highlight::DarkBlue, RGBColor::new(0, 0, 128)),
    (Highlight::DarkCyan, RGBColor::new(0, 128, 128)),
    (Highlight::DarkGreen, RGBColor::new(0, 128, 0)),
    (Highlight::DarkMagenta, RGBColor::new(128, 0, 128)),
    (Highlight::DarkRed, RGBColor::new(128, 0, 0)),
    (Highlight::DarkYellow, RGBColor::new(128, 128, 0)),
    (Highlight::DarkGray, RGBColor::new(128, 128, 128)),
    (Highlight::LightGray, RGBColor::new(192, 192, 192)),
];

/// The colour a highlight paints; `None` for no highlight.
pub(super) fn color(value: Highlight) -> Option<RGBColor> {
    HIGHLIGHTS
        .iter()
        .find_map(|&(kind, color)| (kind == value).then_some(color))
}

/// The highlight of exactly this colour.
pub(super) fn named(color: RGBColor) -> Option<Highlight> {
    HIGHLIGHTS
        .iter()
        .find_map(|&(kind, rgb)| (color == rgb).then_some(kind))
}
