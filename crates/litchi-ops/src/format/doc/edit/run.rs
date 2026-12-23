//! Run assignments, their operands and saved values.

use litchi_core::{FileFormat, VerticalPosition};
use litchi_doc::body_text::{
    CharacterEffect, CharacterProperty, CharacterValue, ScriptFont, TextTarget,
};
use litchi_doc::parts::chp::{CharacterPosition, HighlightColor, UnderlineStyle};

use super::super::{marks_write, node, parts, spec};
use super::{boolean, font_slot_names, invalid, layout_twips};
use crate::error::{Code, Error, Result};
use crate::props::PropValue;
use crate::value::{Base, ColorContext, LengthSpec, Scalar, ValueType};

/// One formatting assignment of a `set` call.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Format {
    Effect(CharacterEffect, bool),
    Highlight(HighlightColor),
    Bold(bool),
    Italic(bool),
    Underline(UnderlineStyle),
    Script(VerticalPosition, bool),
    RightToLeft(bool),
    ComplexBold(bool),
    ComplexItalic(bool),
    NoProof(bool),
    ComplexSize(u16),
    Kerning(u16),
    Position(CharacterPosition),
    ScriptFont(ScriptFont, String),
    Fill([u8; 3]),
    Spacing(i16),
    Size(u16),
    Color(Option<[u8; 3]>),
    Font(String),
    FontSlots(Box<[String; 5]>),
    /// A character style, by stylesheet index.
    Style(u16),
}

impl Format {
    pub(super) const fn is_effect(&self) -> bool {
        matches!(self, Self::Effect(..) | Self::Highlight(_))
    }

    pub(super) fn run_only_key(&self) -> Option<&'static str> {
        Some(match self {
            Self::Effect(effect, _) => effect.wire_name(),
            Self::Highlight(_) => "highlight",
            Self::Script(..) => "vertAlign",
            Self::Spacing(_) => "charSpacing",
            Self::RightToLeft(_) => "rtl",
            Self::ComplexBold(_) => "bold.cs",
            Self::ComplexItalic(_) => "italic.cs",
            Self::NoProof(_) => "noproof",
            Self::ComplexSize(_) => "size.cs",
            Self::Kerning(_) => "kern",
            Self::Position(_) => "position",
            Self::ScriptFont(ScriptFont::Latin, _) => "font.latin",
            Self::ScriptFont(ScriptFont::EastAsian, _) => "font.ea",
            Self::ScriptFont(ScriptFont::Complex, _) => "font.cs",
            Self::Fill(_) => "fill",
            _ => return None,
        })
    }

    pub(super) fn font_names(&self) -> impl Iterator<Item = &str> {
        let names: &[String] = match self {
            Self::Font(name) => std::slice::from_ref(name),
            Self::FontSlots(names) => names.as_slice(),
            _ => &[],
        };
        names
            .iter()
            .map(String::as_str)
            .filter(|name| !name.is_empty())
    }

    /// Whether `run` already reads as this value.
    pub(super) fn holds(&self, run: &litchi_doc::Run, font: Option<&str>, replay: bool) -> bool {
        match self {
            // Dumps distinguish explicit false from an absent toggle.
            // Ordinary setters compare the effective boolean instead.
            Self::Effect(effect, value) if replay => effect.value(run.properties()) == Some(*value),
            Self::Highlight(value) if replay => run.properties().highlight == Some(*value),
            Self::Effect(effect, value) => {
                effect.value(run.properties()).unwrap_or(false) == *value
            },
            Self::Highlight(value) => {
                run.properties().highlight.unwrap_or(HighlightColor::None) == *value
            },
            Self::Bold(value) if replay => run.bold() == Some(*value),
            Self::Italic(value) if replay => run.italic() == Some(*value),
            Self::Bold(value) => run.bold().unwrap_or(false) == *value,
            Self::Italic(value) => run.italic().unwrap_or(false) == *value,
            Self::Underline(value) => run.underline_style() == *value,
            Self::Script(position, enabled) => {
                (run.properties().vertical_position == *position) == *enabled
            },
            Self::RightToLeft(value) => run.properties().is_bidi == Some(*value),
            Self::ComplexBold(value) => run.properties().is_bold_bidi == Some(*value),
            Self::ComplexItalic(value) => run.properties().is_italic_bidi == Some(*value),
            Self::NoProof(value) => run.properties().is_no_proof == Some(*value),
            Self::ComplexSize(value) => run.properties().font_size_bidi == Some(*value),
            Self::Kerning(value) => run.properties().kerning == Some(*value),
            Self::Position(value) => run.properties().position == *value,
            Self::ScriptFont(..) => false,
            Self::Fill(rgb) => node::run_fill(run) == Some(*rgb),
            Self::Spacing(value) => run.properties().char_spacing == Some(*value),
            Self::Size(value) => run.font_size() == Some(*value),
            Self::Color(value) => {
                run.color().map(|(red, green, blue)| [red, green, blue]) == *value
            },
            Self::Font(value) => font == Some(value.as_str()),
            // A resolved name cannot prove that the same direct modifiers
            // exist. The native edit compares the complete stored fragment.
            Self::FontSlots(_) => false,
            Self::Style(istd) => {
                run.properties()
                    .style_index
                    .unwrap_or(parts::DEFAULT_CHARACTER_STYLE)
                    == *istd
            },
        }
    }

    /// An effective font alone cannot prove that the replay preserved the
    /// stored modifiers. Check every slot, including those left inherited.
    pub(super) fn matches_saved(
        &self,
        doc: &litchi_doc::Document,
        run: &litchi_doc::Run,
    ) -> Result<bool> {
        if let Self::ScriptFont(slot, name) = self {
            return Ok(match slot.index(run.properties()) {
                Some(index) => doc.font_name(index)? == Some(name.as_str()),
                None => false,
            });
        }
        if let Self::FontSlots(expected) = self {
            let Some(slots) = litchi_doc::writer::font_table::direct_font_slots(doc, run) else {
                return Ok(false);
            };
            return Ok(font_slot_names(doc, slots)? == **expected);
        }
        let font = match (self, run.font_index()) {
            (Self::Font(_), Some(index)) => doc.font_name(index)?,
            _ => None,
        };
        Ok(self.holds(run, font, false))
    }

    pub(super) fn stage(
        &self,
        edit: &mut litchi_doc::Edit<'static>,
        target: TextTarget,
        replay: bool,
    ) -> Result<()> {
        let mut set_value = |value| {
            if self.is_effect() && replay {
                edit.stage_explicit_run_effect(target, value)
            } else if replay || self.is_effect() {
                edit.stage_character_value(target, value)
            } else {
                edit.set_character_value(target, value)
            }
        };
        match self {
            Self::Bold(value) => {
                edit.set_character_property(target, CharacterProperty::Bold, *value)
            },
            Self::Italic(value) => {
                edit.set_character_property(target, CharacterProperty::Italic, *value)
            },
            Self::RightToLeft(v) => set_value(CharacterValue::RightToLeft(*v)),
            Self::ComplexBold(v) => set_value(CharacterValue::ComplexBold(*v)),
            Self::ComplexItalic(v) => set_value(CharacterValue::ComplexItalic(*v)),
            Self::NoProof(v) => set_value(CharacterValue::NoProof(*v)),
            Self::ComplexSize(v) => set_value(CharacterValue::ComplexSize(*v)),
            Self::Kerning(v) => set_value(CharacterValue::Kerning(*v)),
            Self::Position(v) => set_value(CharacterValue::Position(*v)),
            Self::ScriptFont(slot, name) => set_value(CharacterValue::ScriptFont(*slot, name)),
            Self::Fill(rgb) => set_value(CharacterValue::Fill(*rgb)),
            Self::Spacing(value) => set_value(CharacterValue::Spacing(*value)),
            Self::Underline(value) => {
                // Retain the Boolean path for existing assignments. A non-Boolean
                // KUL operand needs a reversible fragment instead.
                if matches!(value, UnderlineStyle::None | UnderlineStyle::Single) {
                    use litchi_doc::body_text::{Error as BodyError, Refusal};
                    let result = edit.set_character_property(
                        target,
                        CharacterProperty::Underline,
                        *value == UnderlineStyle::Single,
                    );
                    if !matches!(
                        result,
                        Err(litchi_doc::package::edit::Error::Body(BodyError::Refused(
                            Refusal::FormattingDependency
                        )))
                    ) {
                        return result.map_err(Error::from);
                    }
                }
                edit.stage_character_value(target, CharacterValue::Underline(*value))
            },
            Self::Script(position, enabled) => set_value(match (position, enabled) {
                (VerticalPosition::Superscript, true) => CharacterValue::Superscript,
                (VerticalPosition::Subscript, true) => CharacterValue::Subscript,
                _ => CharacterValue::Baseline,
            }),
            Self::Effect(effect, enabled) => set_value(CharacterValue::Effect(*effect, *enabled)),
            Self::Highlight(color) => set_value(CharacterValue::Highlight(*color)),
            Self::Size(value) => set_value(CharacterValue::Size(*value)),
            Self::Color(value) => set_value(CharacterValue::Color(*value)),
            // Older v2 batches use the builder's three modifiers. A slot
            // list specifies the complete direct assignment instead.
            Self::FontSlots(names) => set_value(CharacterValue::FontSlots(
                names
                    .each_ref()
                    .map(|name| (!name.is_empty()).then_some(name.as_str())),
            )),
            Self::Font(value) if replay => set_value(CharacterValue::DefaultFont(value)),
            Self::Font(value) => set_value(CharacterValue::Font(value)),
            Self::Style(istd) => set_value(CharacterValue::Style(*istd)),
        }
        .map_err(Error::from)
    }
}

pub(super) fn fill(value: &PropValue<'_>) -> Result<[u8; 3]> {
    color(value)
        .map_err(|e| e.with_property_wire("fill"))?
        .ok_or_else(|| invalid("DOC fill requires opaque RGB", "fill"))
}

pub(super) fn run_script(name: &str, value: &PropValue<'_>) -> Result<Option<(usize, Format)>> {
    use spec::{RUN_PROPS, RUN_SCRIPT};
    let Some((index, spec)) = RUN_PROPS[RUN_SCRIPT..]
        .iter()
        .enumerate()
        .find(|(_, s)| s.name.eq_ignore_ascii_case(name))
    else {
        return Ok(None);
    };
    let key = spec.name;
    let format = match index {
        0 => Format::RightToLeft(boolean(value, key)?),
        1 => Format::ComplexBold(boolean(value, key)?),
        2 => Format::ComplexItalic(boolean(value, key)?),
        3 => Format::NoProof(boolean(value, key)?),
        4 => Format::ComplexSize(size(value).map_err(|e| e.with_property_wire(key))?),
        5 => Format::Kerning(
            u16::try_from(marks_write::int(value, key)?)
                .ok()
                .filter(|&n| n <= 3276)
                .ok_or_else(|| invalid("DOC kerning requires 0 through 3276 half-points", key))?,
        ),
        6 => {
            let twips = layout_twips(value, key, true)?;
            let bad = || {
                invalid(
                    "DOC position requires whole half-points within ±1584 points",
                    key,
                )
            };
            if twips % 10 != 0 {
                return Err(bad());
            }
            Format::Position(CharacterPosition::new(twips / 10).map_err(|_| bad())?)
        },
        7..=9 => {
            let slot = [
                ScriptFont::Latin,
                ScriptFont::EastAsian,
                ScriptFont::Complex,
            ][index - 7];
            let name = value
                .as_text()
                .filter(|s| !s.is_empty())
                .ok_or_else(|| invalid("DOC requires a registered font name", key))?;
            Format::ScriptFont(slot, name.to_owned())
        },
        11 | 12 => Format::Fill(fill(value)?),
        10 => Format::RightToLeft(marks_write::token(value, spec.ty, key)? == "rtl"),
        _ => return Ok(None),
    };
    Ok(Some((index, format)))
}

pub(super) fn run_effect(name: &str, value: &PropValue<'_>) -> Result<Option<Format>> {
    use CharacterEffect as E;
    use HighlightColor as H;
    if name.eq_ignore_ascii_case("highlight") {
        return value
            .with_coerced(ValueType::Token(&spec::HIGHLIGHT), |value| {
                let Some(Scalar::Token(token)) = value else {
                    return Err(invalid(
                        "DOC highlight requires a palette color",
                        "highlight",
                    ));
                };
                [
                    H::None,
                    H::Black,
                    H::Blue,
                    H::Cyan,
                    H::Green,
                    H::Magenta,
                    H::Red,
                    H::Yellow,
                    H::White,
                    H::DarkBlue,
                    H::DarkCyan,
                    H::DarkGreen,
                    H::DarkMagenta,
                    H::DarkRed,
                    H::DarkYellow,
                    H::DarkGray,
                    H::LightGray,
                ]
                .into_iter()
                .find(|&color| parts::highlight(color) == token)
                .map(|color| Some(Format::Highlight(color)))
                .ok_or_else(|| invalid("unknown DOC highlight color", "highlight"))
            })
            .map_err(|error| {
                error
                    .with_property_wire("highlight")
                    .with_format(FileFormat::Doc)
            });
    }
    [
        E::Strike,
        E::DoubleStrike,
        E::Caps,
        E::SmallCaps,
        E::Vanish,
        E::Outline,
        E::Shadow,
        E::Emboss,
        E::Imprint,
    ]
    .into_iter()
    .find(|effect| name.eq_ignore_ascii_case(effect.wire_name()))
    .map(|effect| boolean(value, effect.wire_name()).map(|enabled| Format::Effect(effect, enabled)))
    .transpose()
}

pub(super) fn underline(value: &PropValue<'_>) -> Result<UnderlineStyle> {
    value
        .with_coerced(ValueType::Token(&spec::UNDERLINE), |value| match value {
            Some(Scalar::Token("none")) => Ok(UnderlineStyle::None),
            Some(Scalar::Token("single")) => Ok(UnderlineStyle::Single),
            Some(Scalar::Token("double")) => Ok(UnderlineStyle::Double),
            Some(Scalar::Token("dotted")) => Ok(UnderlineStyle::Dotted),
            Some(Scalar::Token("words")) => Ok(UnderlineStyle::WordsOnly),
            Some(Scalar::Token(_)) => Err(Error::new(
                Code::UnsupportedCapability,
                "DOC supports writing none, single, words, double and dotted underlines",
            )
            .with_property_wire("underline")
            .with_format(FileFormat::Doc)),
            _ => Err(invalid(
                "DOC underline requires an underline token",
                "underline",
            )),
        })
        .map_err(|error| {
            error
                .with_property_wire("underline")
                .with_format(FileFormat::Doc)
        })
}

pub(super) fn size(value: &PropValue<'_>) -> Result<u16> {
    value
        .with_coerced(ValueType::Length(LengthSpec::FONT_SIZE), |value| {
            let Some(Scalar::Length(value)) = value else {
                return Err(invalid("DOC size requires a font-size length", "size"));
            };
            let emu = value.emu();
            if emu <= 0 || emu % 6_350 != 0 {
                return Err(invalid(
                    "DOC size must be a positive whole half-point",
                    "size",
                ));
            }
            u16::try_from(emu / 6_350)
                .ok()
                .filter(|half_points| (2..=3276).contains(half_points))
                .ok_or_else(|| invalid("DOC size must be 1 through 1638 points", "size"))
        })
        .map_err(|error| {
            error
                .with_property_wire("size")
                .with_format(FileFormat::Doc)
        })
}

pub(in crate::format::doc) fn color(value: &PropValue<'_>) -> Result<Option<[u8; 3]>> {
    value
        .with_coerced(ValueType::Color(ColorContext::Word), |value| {
            let Some(Scalar::Color(color)) = value else {
                return Err(invalid("DOC color requires a color value", "color"));
            };
            if !color.transforms().is_empty() {
                return Err(unsupported_color());
            }
            match color.base() {
                Base::Auto => Ok(None),
                Base::Rgb(rgba) if rgba.alpha() == 255 => {
                    Ok(Some([rgba.red(), rgba.green(), rgba.blue()]))
                },
                _ => Err(unsupported_color()),
            }
        })
        .map_err(|error| {
            error
                .with_property_wire("color")
                .with_format(FileFormat::Doc)
        })
}

fn unsupported_color() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "DOC run colors are opaque RGB values or `auto`",
    )
    .with_property_wire("color")
    .with_format(FileFormat::Doc)
}
