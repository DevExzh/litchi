//! Script slots shared by run and stylesheet properties.
use super::{Rtf, spec};
use crate::node::Value;
use crate::value::{Length, Tokens};
use litchi_core::Position;
use litchi_rtf::font::Theme;
use litchi_rtf::style::Property as P;
use litchi_rtf::text::Format;
use std::borrow::Cow;

pub(super) static THEMES: &[&str] = &[
    "majorAscii",
    "majorHAnsi",
    "majorEastAsia",
    "majorBidi",
    "minorAscii",
    "minorHAnsi",
    "minorEastAsia",
    "minorBidi",
];
pub(super) static THEME: Tokens = Tokens::new("theme font", THEMES, &[]);
pub(super) static ROLES: &[Theme] = &[
    Theme::MajorLatin,
    Theme::MajorHighAnsi,
    Theme::MajorDoubleByte,
    Theme::MajorBidi,
    Theme::MinorLatin,
    Theme::MinorHighAnsi,
    Theme::MinorDoubleByte,
    Theme::MinorBidi,
];

pub(super) const START: usize = 26;
pub(super) static FONTS: [P; 4] = [
    P::AsciiFont,
    P::HighAnsiFont,
    P::EastAsianFont,
    P::ComplexFont,
];
pub(super) static KEYS: [P; 7] = [
    P::ComplexSize,
    P::ComplexBold,
    P::ComplexItalic,
    P::Kerning,
    P::Language,
    P::EastAsianLanguage,
    P::ComplexLanguage,
];

pub(super) fn read<'a>(
    doc: &'a Rtf,
    run: Option<Format<'a>>,
    style: Option<Position>,
    index: usize,
) -> Option<Value<'a>> {
    let package = &doc.0.package;
    let source = |key| {
        run.or_else(|| {
            Some(
                package
                    .body()
                    .style_format(package.style_property_source(style?, key)?),
            )
        })
    };
    let font = |key| source(key)?.script_font(key);
    let i = index.checked_sub(START)?;
    Some(match i {
        0..=2 => {
            let a = font(P::AsciiFont);
            let b = font(P::HighAnsiFont);
            let both = a.zip(b).is_some_and(|(a, b)| a.name() == b.name());
            let slot = match i {
                0 if both => a?,
                1 if !both => a?,
                2 if !both => b?,
                _ => return None,
            };
            Value::Text(Cow::Borrowed(slot.name()))
        },
        3 | 4 => Value::Text(Cow::Borrowed(font(FONTS[i - 1])?.name())),
        5..=11 => {
            let key = KEYS[i - 5];
            let n = source(key)?.script_value(key)?;
            match i {
                5 => Value::Length(Length::from_half_points(n.into())),
                6 | 7 => Value::Bool(n != 0),
                8 => Value::Int(n.into()),
                _ => Value::Text(
                    litchi_core::language::language_tag(n)
                        .map_or_else(|| Cow::Owned(n.to_string()), Cow::Borrowed),
                ),
            }
        },
        12..=15 => {
            let theme = font(FONTS[i - 12])?.theme()?;
            Value::Token(THEMES[theme as usize])
        },
        _ => return None,
    })
}

pub(super) fn readable(format: Format<'_>) -> &'static [crate::node::spec::PropSpec] {
    if format.has_script_format() {
        spec::RUN_PROPS
    } else {
        &spec::RUN_PROPS[..START]
    }
}

impl Rtf {
    // Replay escapes each UTF-16 unit as a Unicode control. Use the
    // retained UTF-8 length as an upper bound and reserve the groups,
    // properties and resource references of each run and paragraph.
    pub(crate) fn near_replay_limit(&self) -> bool {
        self.0.package.body().len() >= self.replay_text_capacity()
    }

    pub(crate) fn replay_text_capacity(&self) -> usize {
        let package = &self.0.package;
        let controls = package
            .raw()
            .blocks()
            .len()
            .saturating_mul(64)
            .saturating_add(package.paragraph_count().saturating_mul(160));
        litchi_rtf::read::SourceLimits::DEFAULT_MAX_EVENTS.saturating_sub(controls)
    }
}

impl super::Node<'_> {
    pub(crate) fn skip_script_property(
        &self,
        key: &str,
        limit: bool,
        warned: &mut bool,
        warnings: &mut Vec<crate::Error>,
    ) -> bool {
        let reason = if limit
            && (key.starts_with("font.")
                || key.starts_with("lang.")
                || matches!(key, "size.cs" | "bold.cs" | "italic.cs" | "kern"))
        {
            "RTF dump omitted script properties near the replay event limit"
        } else if key.ends_with("Theme") {
            "RTF dump uses the font names because the new file has no source theme"
        } else {
            // A duplicate primary font would conflict with the explicit
            // Latin assignment on a fresh run.
            return !limit
                && key == "font"
                && self
                    .as_run()
                    .is_some_and(|run| run.format().script_font(P::AsciiFont).is_some());
        };
        if !*warned {
            *warned = true;
            warnings.push(
                crate::Error::new(crate::Code::UnsupportedProperty, reason)
                    .with_format(litchi_core::FileFormat::Rtf),
            );
        }
        true
    }
}
