//! Read-only suffixes shared by the registry and direct object views.
use super::{DRAWING_COLOR, FONT_SIZE, PropSpec, SPACING, ValueType};

pub(super) static ROOT: &[PropSpec] = &[
    PropSpec::new("theme.name", ValueType::Text),
    PropSpec::new("theme.colorScheme", ValueType::Text),
    PropSpec::new("theme.fontScheme", ValueType::Text),
    PropSpec::new("theme.formatScheme", ValueType::Text),
    PropSpec::new("extended.lines", ValueType::Int),
    PropSpec::new("extended.paragraphs", ValueType::Int),
    PropSpec::new("extended.applicationVersion", ValueType::Text),
];

macro_rules! effective {
    ($($key:literal : $ty:expr),*) => {
        pub(super) static TEXT: &[PropSpec] = &[
            $(PropSpec::new(concat!("effective.", $key), $ty),)*
            $(PropSpec::new(concat!("effective.", $key, ".src"), ValueType::Text),)*
            PropSpec::new("phIndex", ValueType::Int),
            PropSpec::new("inheritedFrom", ValueType::Text),
        ];
    };
}
effective!(
    "font": ValueType::Text,
    "font.latin": ValueType::Text,
    "font.ea": ValueType::Text,
    "font.cs": ValueType::Text,
    "size": FONT_SIZE,
    "color": DRAWING_COLOR,
    "bold": ValueType::Bool,
    "italic": ValueType::Bool,
    "underline": ValueType::Text,
    "strike": ValueType::Text,
    "align": ValueType::Text,
    "direction": ValueType::Text,
    "lineSpacing": ValueType::Text,
    "spaceBefore": ValueType::Length(SPACING),
    "spaceAfter": ValueType::Length(SPACING)
);

/// Insert after the existing readable keys, before any add-only aliases.
pub(super) const fn extend<const N: usize>(
    base: &[PropSpec],
    at: usize,
    extra: &[PropSpec],
) -> [PropSpec; N] {
    let mut out = [base[0]; N];
    let count = N - base.len();
    let mut i = 0;
    while i < N {
        out[i] = if i < at {
            base[i]
        } else if i < at + count {
            extra[i - at]
        } else {
            base[i - count]
        };
        i += 1;
    }
    out
}
