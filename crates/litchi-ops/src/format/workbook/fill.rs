//! Shared Excel pattern fill vocabulary.

use super::spec::FILL_PATTERN;

/// OfficeCLI accepts optional spaces and hyphens in pattern names and aliases.
pub(crate) fn normalize_fill_pattern_value(
    value: &crate::PropValue<'_>,
) -> Option<crate::PropValue<'static>> {
    let crate::PropValue::Text(value) = value else {
        return None;
    };
    let compact = value
        .trim()
        .bytes()
        .filter(|c| !matches!(c, b' ' | b'-'))
        .map(|c| c.to_ascii_lowercase());
    let matches = |token: &str| {
        compact
            .clone()
            .eq(token.bytes().map(|c| c.to_ascii_lowercase()))
    };
    let values = FILL_PATTERN.values();
    let token = values
        .iter()
        .copied()
        .find(|token| matches(token))
        .or_else(|| {
            FILL_PATTERN
                .alias_pairs()
                .iter()
                .find(|(alias, _)| matches(alias))
                .map(|&(_, index)| values[usize::from(index)])
        })?;
    Some(crate::PropValue::Text(std::borrow::Cow::Borrowed(token)))
}
