#![expect(
    clippy::arbitrary_source_item_ordering,
    reason = "items remain grouped by OOXML schema family and package lifecycle"
)]
#![expect(
    clippy::cast_possible_truncation,
    reason = "OOXML numeric values are bounded before conversion"
)]
#![expect(
    clippy::expect_used,
    reason = "the invariant is established immediately before extraction"
)]
#![expect(
    clippy::match_same_arms,
    reason = "separate arms document distinct OOXML grammar cases"
)]
#![expect(
    clippy::module_name_repetitions,
    reason = "public names retain established OOXML facade terminology"
)]
#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
#![expect(
    clippy::trivially_copy_pass_by_ref,
    reason = "the public API shape is retained for compatibility"
)]
//! Pure list resolution and counter state for `WordprocessingML` paragraphs.

use crate::error::{Error, Result};
use crate::numbering::{
    Collection, Definition, Format, Instance, Level, Paragraph, Restart, Suffix,
};
use std::collections::{HashMap, HashSet};

const MAX_LEVEL_TEXT_BYTES: usize = 4096;
const MAX_LABEL_BYTES: usize = 8192;

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ListMarker {
    Text(String),
    PictureBullet { id: u32 },
    UnsupportedFormat { format: String, value: i64 },
}

/// Markdown-relevant semantic kind of a resolved numbering level.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ListKind {
    /// A numbering level with a visible bullet marker.
    Unordered,
    /// A numbering level whose marker is derived from a counter.
    Ordered,
    /// A `none` level suppresses the number but can still carry literal text.
    Unmarked,
}

/// Detailed result of advancing one numbering instance.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ResolvedListMarker {
    pub format: Format,
    pub kind: ListKind,
    pub value: i64,
    pub marker: ListMarker,
    pub suffix: Suffix,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListItem {
    pub paragraph_index: usize,
    pub numbering: Paragraph,
    pub marker: ListMarker,
    pub suffix: Suffix,
    pub text: String,
}

/// A package-resolved list item with its counter and level semantics retained.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ResolvedListItem {
    pub paragraph_index: usize,
    pub numbering: Paragraph,
    pub format: Format,
    pub kind: ListKind,
    pub value: i64,
    pub marker: ListMarker,
    pub suffix: Suffix,
    pub text: String,
}

impl From<ResolvedListItem> for ListItem {
    fn from(value: ResolvedListItem) -> Self {
        Self {
            paragraph_index: value.paragraph_index,
            numbering: value.numbering,
            marker: value.marker,
            suffix: value.suffix,
            text: value.text,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct ListCounterState {
    // Instances sharing an abstract definition continue the same sequence.
    counters: HashMap<u32, [Option<i64>; 9]>,
    started: HashSet<(u32, u8)>,
}

/// Resolve an immutable level, applying a concrete instance's level override.
fn resolve_level(num: &Instance, abstract_num: &Definition, level: u8) -> Level {
    let level_override = num.overrides().iter().find(|value| value.level == level);
    match level_override.and_then(|value| value.definition.clone()) {
        Some(value) => value,
        // ECMA-376 §17.9.12 makes singleLevel a UI hint. Like LibreOffice,
        // give an absent level its own decimal counter, even under a bullet.
        None => abstract_num.level(level).cloned().unwrap_or_else(|| Level {
            start: 1,
            level_text: Some(format!("%{}.", level + 1)),
            ..Level::new(level)
        }),
    }
}

impl ListCounterState {
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Advance one numbered paragraph and return its typed marker and suffix.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn advance(
        &mut self,
        numbering: &Collection,
        properties: Paragraph,
    ) -> Result<(ListMarker, Suffix)> {
        let resolved = self.advance_resolved(numbering, properties)?;
        Ok((resolved.marker, resolved.suffix))
    }

    /// Advance one numbered paragraph while retaining format and counter data.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn advance_resolved(
        &mut self,
        numbering: &Collection,
        properties: Paragraph,
    ) -> Result<ResolvedListMarker> {
        if properties.num_id == 0 {
            return Err(invalid("numId 0 cancels numbering and cannot be advanced"));
        }
        if properties.level > 8 {
            return Err(invalid(&format!(
                "invalid numbering level '{}'",
                properties.level
            )));
        }
        let num_id = properties.num_id;
        let num = numbering
            .get_num(num_id)
            .ok_or_else(|| invalid(&format!("paragraph references missing numId {num_id}")))?;
        let abstract_num = numbering
            .get_abstract_num(num.abstract_num_id())
            .ok_or_else(|| {
                invalid(&format!(
                    "numId {num_id} references a missing abstract numbering definition"
                ))
            })?;
        self.advance_defined(num, abstract_num, properties)
    }

    /// The package traversal already matched the instance and its definition.
    pub(crate) fn advance_defined(
        &mut self,
        num: &Instance,
        abstract_num: &Definition,
        properties: Paragraph,
    ) -> Result<ResolvedListMarker> {
        let current_level = resolve_level(num, abstract_num, properties.level);
        let counters = self.counters.entry(abstract_num.id()).or_insert([None; 9]);

        for ancestor in 0..properties.level {
            if counters[usize::from(ancestor)].is_none() {
                counters[usize::from(ancestor)] =
                    Some(resolve_level(num, abstract_num, ancestor).start);
            }
        }

        let current_value = {
            let slot = &mut counters[usize::from(properties.level)];
            // A startOverride restarts this level on its first explicit use
            // in this instance. A later parent reset uses the level's start.
            let restart = num
                .overrides()
                .iter()
                .find(|entry| entry.level == properties.level)
                .and_then(|entry| entry.start_override)
                .filter(|_| self.started.insert((num.id(), properties.level)));
            let value = match (restart, *slot) {
                (Some(start), _) => start,
                (None, None) => current_level.start,
                (None, Some(value)) => value
                    .checked_add(1)
                    .ok_or_else(|| invalid("numbering counter overflow"))?,
            };
            *slot = Some(value);
            value
        };

        for deeper in properties.level.saturating_add(1)..=8 {
            // Don't synthesize fallback levels just to reset unused counters.
            if counters[usize::from(deeper)].is_none() {
                continue;
            }
            let should_reset = match resolve_level(num, abstract_num, deeper).restart {
                Restart::Default => true,
                Restart::Never => false,
                Restart::After(restart_level) => properties.level <= restart_level,
            };
            if should_reset {
                counters[usize::from(deeper)] = None;
            }
        }

        let marker = render_marker(num, abstract_num, properties, counters, &current_level)?;
        let kind = if current_level.picture_bullet_id.is_some()
            || current_level.format == Format::Bullet
        {
            ListKind::Unordered
        } else if current_level.format == Format::None {
            ListKind::Unmarked
        } else {
            ListKind::Ordered
        };
        Ok(ResolvedListMarker {
            format: current_level.format,
            kind,
            value: current_value,
            marker,
            suffix: current_level.suffix,
        })
    }
}

fn render_marker(
    num: &Instance,
    abstract_num: &Definition,
    properties: Paragraph,
    counters: &[Option<i64>; 9],
    current: &Level,
) -> Result<ListMarker> {
    if let Some(id) = current.picture_bullet_id {
        return Ok(ListMarker::PictureBullet { id });
    }
    let template = current.level_text.as_deref().unwrap_or_default();
    if template.len() > MAX_LEVEL_TEXT_BYTES {
        return Err(invalid("numbering level text exceeds the expansion limit"));
    }
    if current.format == Format::Bullet {
        return Ok(ListMarker::Text(template.to_owned()));
    }

    let mut output = String::with_capacity(template.len());
    let mut chars = template.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '%'
            && let Some(next @ '1'..='9') = chars.peek().copied()
        {
            chars.next();
            let referenced = next.to_digit(10).expect("digit checked") as u8 - 1;
            if referenced <= properties.level {
                let level = resolve_level(num, abstract_num, referenced);
                let value = counters[usize::from(referenced)].unwrap_or(level.start);
                // [MS-OI29500] 2.1.278 exempts suppressed numbers from isLgl.
                let format = if current.legal && level.format != Format::None {
                    &Format::Decimal
                } else {
                    &level.format
                };
                match format_number(value, format) {
                    Some(rendered) => output.push_str(&rendered),
                    None => {
                        return Ok(ListMarker::UnsupportedFormat {
                            format: format.as_str().to_owned(),
                            value,
                        });
                    },
                }
            }
            if output.len() > MAX_LABEL_BYTES {
                return Err(invalid("expanded list label exceeds the output limit"));
            }
            continue;
        }
        output.push(ch);
        if output.len() > MAX_LABEL_BYTES {
            return Err(invalid("expanded list label exceeds the output limit"));
        }
    }
    Ok(ListMarker::Text(output))
}

fn format_number(value: i64, format: &Format) -> Option<String> {
    match format {
        Format::Decimal => Some(value.to_string()),
        Format::DecimalHalfWidth => Some(value.to_string()),
        Format::DecimalFullWidth | Format::DecimalFullWidth2 => Some(full_width_decimal(value)),
        Format::DecimalZero => {
            if (0..10).contains(&value) {
                Some(format!("0{value}"))
            } else {
                Some(value.to_string())
            }
        },
        Format::Hex => u64::try_from(value).ok().map(|value| format!("{value:X}")),
        Format::LowerLetter => letters(value, false),
        Format::UpperLetter => letters(value, true),
        Format::LowerRoman => roman(value).map(|value| value.to_ascii_lowercase()),
        Format::UpperRoman => roman(value),
        Format::None => Some(String::new()),
        Format::Ordinal
        | Format::CardinalText
        | Format::OrdinalText
        | Format::Chicago
        | Format::IdeographDigital
        | Format::JapaneseCounting
        | Format::Aiueo
        | Format::Iroha
        | Format::JapaneseLegal
        | Format::JapaneseDigitalTenThousand
        | Format::DecimalEnclosedCircle
        | Format::AiueoFullWidth
        | Format::IrohaFullWidth
        | Format::Bullet
        | Format::Ganada
        | Format::Chosung
        | Format::DecimalEnclosedFullStop
        | Format::DecimalEnclosedParen
        | Format::DecimalEnclosedCircleChinese
        | Format::IdeographEnclosedCircle
        | Format::IdeographTraditional
        | Format::IdeographZodiac
        | Format::IdeographZodiacTraditional
        | Format::TaiwaneseCounting
        | Format::IdeographLegalTraditional
        | Format::TaiwaneseCountingThousand
        | Format::TaiwaneseDigital
        | Format::ChineseCounting
        | Format::ChineseLegalSimplified
        | Format::ChineseCountingThousand
        | Format::KoreanDigital
        | Format::KoreanCounting
        | Format::KoreanLegal
        | Format::KoreanDigital2
        | Format::VietnameseCounting
        | Format::RussianLower
        | Format::RussianUpper
        | Format::NumberInDash
        | Format::Hebrew1
        | Format::Hebrew2
        | Format::ArabicAlpha
        | Format::ArabicAbjad
        | Format::HindiVowels
        | Format::HindiConsonants
        | Format::HindiNumbers
        | Format::HindiCounting
        | Format::ThaiLetters
        | Format::ThaiNumbers
        | Format::ThaiCounting
        | Format::BahtText
        | Format::DollarText
        | Format::Custom => None,
    }
}

fn full_width_decimal(value: i64) -> String {
    let decimal = value.to_string();
    let mut output = String::with_capacity(decimal.len().saturating_mul(3));
    for character in decimal.chars() {
        match character {
            '0'..='9' => output.push(
                char::from_u32(u32::from(character) - u32::from('0') + u32::from('\u{ff10}'))
                    .expect("ASCII digit always maps to a full-width digit"),
            ),
            other => output.push(other),
        }
    }
    output
}

fn letters(value: i64, uppercase: bool) -> Option<String> {
    let mut value = u64::try_from(value).ok()?;
    if value == 0 {
        return None;
    }
    let mut output = Vec::new();
    while value != 0 {
        value -= 1;
        output.push(if uppercase { b'A' } else { b'a' } + (value % 26) as u8);
        value /= 26;
        if output.len() > 32 {
            return None;
        }
    }
    output.reverse();
    String::from_utf8(output).ok()
}

fn roman(value: i64) -> Option<String> {
    let mut value = u16::try_from(value).ok()?;
    if value == 0 || value > 3999 {
        return None;
    }
    let mut output = String::new();
    for (amount, digits) in [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ] {
        while value >= amount {
            output.push_str(digits);
            value -= amount;
        }
    }
    Some(output)
}

fn invalid(message: &str) -> Error {
    Error::InvalidFormat(message.to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::numbering::Override;

    fn level(index: u8, start: i64, format: Format, text: &str) -> Level {
        Level {
            level: index,
            start,
            format,
            custom_format: None,
            level_text: Some(text.to_owned()),
            suffix: Suffix::Space,
            restart: Restart::Default,
            legal: false,
            paragraph_style: None,
            picture_bullet_id: None,
        }
    }

    fn numbering(levels: Vec<Level>) -> Collection {
        Collection {
            abstract_nums: vec![Definition {
                id: 1,
                num_type: None,
                num_style_link: None,
                style_link: None,
                restart_numbering_after_break: None,
                levels,
            }],
            nums: vec![Instance {
                id: 4,
                abstract_num_id: 1,
                overrides: Vec::new(),
            }],
            picture_bullets: Vec::new(),
            tolerance: crate::leniency::ToleranceReport::default(),
        }
    }

    #[test]
    fn expands_multilevel_tokens_and_restarts_deeper_levels() {
        let numbering = numbering(vec![
            level(0, 1, Format::Decimal, "%1."),
            level(1, 1, Format::LowerLetter, "%1.%2)"),
        ]);
        let mut state = ListCounterState::new();
        assert_eq!(
            state
                .advance(
                    &numbering,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .unwrap()
                .0,
            ListMarker::Text("1.".to_owned())
        );
        assert_eq!(
            state
                .advance(
                    &numbering,
                    Paragraph {
                        num_id: 4,
                        level: 1
                    }
                )
                .unwrap()
                .0,
            ListMarker::Text("1.a)".to_owned())
        );
        state
            .advance(
                &numbering,
                Paragraph {
                    num_id: 4,
                    level: 0,
                },
            )
            .unwrap();
        assert_eq!(
            state
                .advance(
                    &numbering,
                    Paragraph {
                        num_id: 4,
                        level: 1
                    }
                )
                .unwrap()
                .0,
            ListMarker::Text("2.a)".to_owned())
        );
    }

    #[test]
    fn instances_share_counters_and_restart_each_overridden_level_once() {
        let mut value = numbering(vec![
            level(0, 1, Format::Decimal, "%1."),
            level(1, 1, Format::Decimal, "%1.%2."),
        ]);
        value.nums.push(Instance {
            id: 5,
            abstract_num_id: 1,
            overrides: vec![Override {
                level: 1,
                start_override: Some(5),
                definition: None,
            }],
        });
        let mut state = ListCounterState::new();
        for (num_id, level, expected) in [
            (4, 0, "1."),
            (4, 1, "1.1."),
            (5, 1, "1.5."),
            (4, 1, "1.6."),
            (5, 0, "2."),
            (5, 1, "2.1."),
            (4, 0, "3."),
        ] {
            let (marker, _) = state.advance(&value, Paragraph { num_id, level }).unwrap();
            assert_eq!(marker, ListMarker::Text(expected.to_owned()));
        }
    }

    #[test]
    fn applies_start_override_without_mutating_definition() {
        let mut value = numbering(vec![level(0, 1, Format::Decimal, "%1")]);
        value.nums[0].overrides.push(Override {
            level: 0,
            start_override: Some(7),
            definition: None,
        });
        let mut state = ListCounterState::new();
        assert_eq!(
            state
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .unwrap()
                .0,
            ListMarker::Text("7".to_owned())
        );
        assert_eq!(value.abstract_nums[0].levels[0].start, 1);
    }

    #[test]
    fn detailed_advance_retains_kind_format_and_current_value() {
        let value = numbering(vec![
            level(0, 7, Format::UpperRoman, "%1."),
            level(1, 1, Format::Bullet, "-"),
        ]);
        let mut state = ListCounterState::new();
        let ordered = state
            .advance_resolved(
                &value,
                Paragraph {
                    num_id: 4,
                    level: 0,
                },
            )
            .unwrap();
        assert_eq!(ordered.format, Format::UpperRoman);
        assert_eq!(ordered.kind, ListKind::Ordered);
        assert_eq!(ordered.value, 7);
        assert_eq!(ordered.marker, ListMarker::Text("VII.".to_owned()));

        let bullet = state
            .advance_resolved(
                &value,
                Paragraph {
                    num_id: 4,
                    level: 1,
                },
            )
            .unwrap();
        assert_eq!(bullet.format, Format::Bullet);
        assert_eq!(bullet.kind, ListKind::Unordered);
        assert_eq!(bullet.value, 1);
        assert_eq!(bullet.marker, ListMarker::Text("-".to_owned()));
    }

    #[test]
    fn returns_typed_markers_for_unsupported_and_picture_formats() {
        let value = numbering(vec![level(0, 2, Format::NumberInDash, "%1")]);
        let mut state = ListCounterState::new();
        assert_eq!(
            state
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .unwrap()
                .0,
            ListMarker::UnsupportedFormat {
                format: "numberInDash".to_owned(),
                value: 2
            }
        );

        let mut picture = level(0, 1, Format::Bullet, "ignored");
        picture.picture_bullet_id = Some(3);
        let value = numbering(vec![picture]);
        assert_eq!(
            ListCounterState::new()
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .unwrap()
                .0,
            ListMarker::PictureBullet { id: 3 }
        );
    }

    #[test]
    fn renders_script_independent_extended_number_formats() {
        for (format, start, expected) in [
            (Format::Hex, 255, "FF"),
            (Format::DecimalHalfWidth, 123, "123"),
            (Format::DecimalFullWidth, 123, "１２３"),
            (Format::DecimalFullWidth2, -42, "-４２"),
        ] {
            let value = numbering(vec![level(0, start, format, "%1")]);
            assert_eq!(
                ListCounterState::new()
                    .advance(
                        &value,
                        Paragraph {
                            num_id: 4,
                            level: 0
                        }
                    )
                    .unwrap()
                    .0,
                ListMarker::Text(expected.to_owned())
            );
        }

        let value = numbering(vec![level(0, -1, Format::Hex, "%1")]);
        assert_eq!(
            ListCounterState::new()
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .unwrap()
                .0,
            ListMarker::UnsupportedFormat {
                format: "hex".to_owned(),
                value: -1
            }
        );
    }

    #[test]
    fn rejects_counter_overflow_and_oversized_templates() {
        let value = numbering(vec![level(0, i64::MAX, Format::Decimal, "%1")]);
        let mut state = ListCounterState::new();
        state
            .advance(
                &value,
                Paragraph {
                    num_id: 4,
                    level: 0,
                },
            )
            .unwrap();
        assert!(
            state
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .is_err()
        );

        let value = numbering(vec![level(
            0,
            1,
            Format::Decimal,
            &"x".repeat(MAX_LEVEL_TEXT_BYTES + 1),
        )]);
        assert!(
            ListCounterState::new()
                .advance(
                    &value,
                    Paragraph {
                        num_id: 4,
                        level: 0
                    }
                )
                .is_err()
        );
    }
}
