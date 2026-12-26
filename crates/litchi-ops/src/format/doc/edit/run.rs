//! Run assignments, their operands and saved values.

use litchi_core::{FileFormat, VerticalPosition};
use litchi_doc::body_text::{
    CharacterEffect, CharacterProperty, CharacterValue, CharacterValueProperty, ScriptFont,
    TextTarget,
};
use litchi_doc::parts::chp::{CharacterPosition, HighlightColor, UnderlineStyle};

use super::super::{marks_write, node, parts, spec};
use super::{boolean, font_slot_names, invalid, layout_twips};
use crate::error::{Code, Error, Result};
use crate::props::PropValue;
use crate::value::{Base, ColorContext, LengthSpec, Scalar, ValueType};

/// One formatting assignment of a `set` call.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::format::doc) enum Format {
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
    Ascii(String),
    HighAnsi(String),
    Character(CharacterValue<'static>),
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
            Self::Ascii(_) => "font.ascii",
            Self::HighAnsi(_) => "font.hAnsi",
            Self::Character(value) => value.property().wire_name(),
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

    /// The one font this value names. Slot lists use [`Self::font_names`].
    pub(super) fn font_name(&self) -> Option<&str> {
        match self {
            Self::Font(name)
            | Self::Ascii(name)
            | Self::HighAnsi(name)
            | Self::ScriptFont(_, name) => Some(name),
            _ => None,
        }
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
            Self::ScriptFont(..) | Self::HighAnsi(_) | Self::Ascii(_) => false,
            Self::Character(value) => character_matches(*value, run),
            Self::Fill(rgb) => node::run_fill(run) == Some(*rgb),
            Self::Spacing(value) => run.properties().char_spacing == Some(*value),
            Self::Size(value) => run.font_size() == Some(*value),
            Self::Color(value) => {
                run.color().map(|(red, green, blue)| [red, green, blue]) == *value
            },
            Self::Font(value) => {
                font == Some(value.as_str())
                    && (!replay || run.properties().font_index_other == run.properties().font_index)
            },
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
        if let Self::Character(value) = self {
            return Ok(self.holds(run, None, false) && value.compatible(doc, run));
        }
        if let Self::HighAnsi(name) | Self::Ascii(name) = self {
            let slot = if matches!(self, Self::Ascii(_)) {
                run.properties().font_index
            } else {
                run.properties().font_index_other
            };
            return Ok(match slot {
                Some(i) => doc.font_name(i)? == Some(name.as_str()),
                None => false,
            });
        }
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

    /// The value the native editor stores.
    pub(in crate::format::doc) fn value(&self, replay: bool) -> CharacterValue<'_> {
        use CharacterValue as V;
        match self {
            Self::Bold(v) => V::Bold(*v),
            Self::Italic(v) => V::Italic(*v),
            Self::HighAnsi(name) => V::HighAnsiFont(name),
            Self::Character(value) => *value,
            Self::RightToLeft(v) => V::RightToLeft(*v),
            Self::ComplexBold(v) => V::ComplexBold(*v),
            Self::ComplexItalic(v) => V::ComplexItalic(*v),
            Self::NoProof(v) => V::NoProof(*v),
            Self::ComplexSize(v) => V::ComplexSize(*v),
            Self::Kerning(v) => V::Kerning(*v),
            Self::Position(v) => V::Position(*v),
            Self::ScriptFont(slot, name) => V::ScriptFont(*slot, name),
            Self::Fill(rgb) => V::Fill(*rgb),
            Self::Spacing(v) => V::Spacing(*v),
            Self::Underline(v) => V::Underline(*v),
            Self::Script(VerticalPosition::Superscript, true) => V::Superscript,
            Self::Script(VerticalPosition::Subscript, true) => V::Subscript,
            Self::Script(..) => V::Baseline,
            Self::Effect(effect, on) => V::Effect(*effect, *on),
            Self::Highlight(color) => V::Highlight(*color),
            Self::Size(v) => V::Size(*v),
            Self::Color(v) => V::Color(*v),
            // Older v2 batches use the builder's three modifiers. A slot
            // list specifies the complete direct assignment instead.
            Self::FontSlots(names) => V::FontSlots(
                names
                    .each_ref()
                    .map(|name| (!name.is_empty()).then_some(name.as_str())),
            ),
            Self::Font(name) if replay => V::DefaultFont(name),
            Self::Font(name) | Self::Ascii(name) => V::Font(name),
            Self::Style(istd) => V::Style(*istd),
        }
    }

    pub(super) fn stage(
        &self,
        edit: &mut litchi_doc::Edit<'static>,
        target: impl Into<Span>,
        replay: bool,
    ) -> Result<()> {
        let value = self.value(replay);
        let target = match target.into() {
            Span::Body(target) => target,
            Span::Story(range) => {
                return edit.format_story_text(range, value).map_err(Error::from);
            },
        };
        let mut set = |property, on| edit.set_character_property(target, property, on);
        match self {
            Self::Bold(on) => set(CharacterProperty::Bold, *on),
            Self::Italic(on) => set(CharacterProperty::Italic, *on),
            Self::Underline(style) => {
                // Retain the Boolean path for existing assignments. A non-Boolean
                // KUL operand needs a reversible fragment instead.
                if matches!(style, UnderlineStyle::None | UnderlineStyle::Single) {
                    use litchi_doc::body_text::{Error as BodyError, Refusal};
                    let result = set(
                        CharacterProperty::Underline,
                        *style == UnderlineStyle::Single,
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
                edit.stage_character_value(target, value)
            },
            _ if self.is_effect() && replay => edit.stage_explicit_run_effect(target, value),
            Self::Character(_) => edit.stage_character_value(target, value),
            _ if replay || self.is_effect() => edit.stage_character_value(target, value),
            _ => edit.set_character_value(target, value),
        }
        .map_err(Error::from)
    }
}

/// The text a [`Format`] applies to: text of the body, or text of a header,
/// a footer or a note by its document character positions.
#[derive(Clone, Copy)]
pub(super) enum Span {
    Body(TextTarget),
    Story(litchi_doc::CpRange),
}

impl From<TextTarget> for Span {
    fn from(target: TextTarget) -> Self {
        Self::Body(target)
    }
}

pub(super) fn fill(name: &str, value: &PropValue<'_>) -> Result<[u8; 3]> {
    super::decoration::shading_color(value, name)?
        .ok_or_else(|| invalid("DOC fill requires opaque RGB", "fill"))
}

pub(super) fn run_script(name: &str, value: &PropValue<'_>) -> Result<Option<Format>> {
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
        11 => Format::Fill(fill(name, value)?),
        12 => Format::Character(CharacterValue::Shading(match value.as_text() {
            Some(text) if text.contains(';') => super::decoration::shade(text)?,
            _ => litchi_doc::parts::pap::Shading {
                background_color: super::decoration::shading_color(value, key)?.map(Into::into),
                ..Default::default()
            },
        })),
        13 | 14 => {
            let face = value
                .as_text()
                .filter(|s| !s.is_empty())
                .ok_or_else(|| invalid("expected a font name", key))?
                .to_owned();
            if index == 13 {
                Format::Ascii(face)
            } else {
                Format::HighAnsi(face)
            }
        },
        15..=23 => Format::Character(character(index, key, spec.ty, value)?),
        10 => Format::RightToLeft(marks_write::token(value, spec.ty, key)? == "rtl"),
        _ => return Ok(None),
    };
    Ok(Some(format))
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
    let name = marks_write::token(value, ValueType::Token(&spec::UNDERLINE), "underline")?;
    spec::underline_style(name).ok_or_else(|| invalid("unknown DOC underline", "underline"))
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

#[cold]
pub(super) fn refused(props: &crate::Props<'_>, key: &str, message: &str) -> Error {
    let name = props
        .iter()
        .find(|(k, _)| {
            k.eq_ignore_ascii_case(key) || key == "vanish" && k.eq_ignore_ascii_case("hidden")
        })
        .map_or(key, |(k, _)| k.as_str());
    unsupported(name, message)
}

#[cold]
pub(in crate::format::doc) fn unsupported(name: &str, message: &str) -> Error {
    Error::new(Code::UnsupportedProperty, message.to_owned())
        .with_property_wire(name)
        .with_format(FileFormat::Doc)
}

fn character(
    index: usize,
    key: &'static str,
    ty: ValueType,
    value: &PropValue<'_>,
) -> Result<CharacterValue<'static>> {
    use CharacterValue as V;
    let text = || {
        value
            .as_text()
            .filter(|v| !v.trim().is_empty())
            .ok_or_else(|| invalid("expected nonempty text", key))
    };
    Ok(match index {
        15 | 21 => {
            let name = marks_write::token(value, ty, key)?;
            let ValueType::Token(tokens) = ty else {
                unreachable!()
            };
            let code = tokens
                .values()
                .iter()
                .position(|&s| s == name)
                .ok_or_else(|| invalid("unknown character token", key))?
                as u8;
            if index == 15 {
                V::FontHint(code)
            } else {
                V::Emphasis(code)
            }
        },
        16 => V::UnderlineColor(super::decoration::shading_color(value, key)?),
        17 => {
            let n = marks_write::int(value, key)?;
            if !(1..=600).contains(&n) {
                return Err(invalid("scale must be 1 through 600 percent", key));
            }
            V::Scale(n as u16)
        },
        18..=20 => {
            use litchi_core::language::{language_id, language_tag};
            let tag = text()?;
            let id = language_id(tag)
                .filter(|&id| {
                    !tag.contains(['-', '_'])
                        || language_tag(id).is_some_and(|s| s.eq_ignore_ascii_case(tag))
                })
                .ok_or_else(|| {
                    unsupported(
                        key,
                        "DOC requires a language with a Windows language identifier",
                    )
                })?;
            V::Language(
                [
                    ScriptFont::Latin,
                    ScriptFont::EastAsian,
                    ScriptFont::Complex,
                ][index - 18],
                id,
            )
        },
        22 => V::SnapToGrid(boolean(value, key)?),
        23 => {
            let line = super::decoration::border(text()?, key)?;
            if let Some((code, message)) =
                super::decoration::border_issue(super::ParagraphValue::Border(0, line))
            {
                return Err(Error::new(code, message)
                    .with_format(FileFormat::Doc)
                    .with_property_wire(key));
            }
            V::Border(line)
        },
        _ => unreachable!(),
    })
}

fn character_matches(value: CharacterValue<'_>, run: &litchi_doc::Run) -> bool {
    use CharacterValue as V;
    use litchi_doc::parts::chp::CharacterColor;
    let p = run.properties();
    match value {
        V::FontHint(n) => p.script_hint == Some(n.into()),
        V::UnderlineColor(c) => {
            p.underline_color
                == Some(c.map_or(CharacterColor::Automatic, |[r, g, b]| {
                    CharacterColor::Rgb(r, g, b)
                }))
        },
        V::Scale(n) => p.char_scale == Some(n),
        V::Emphasis(n) => run.emphasis() == Some(n),
        V::SnapToGrid(on) => run.snap_to_grid() == Some(on),
        V::Language(slot, id) => {
            Some(id)
                == match slot {
                    ScriptFont::Latin => p.language_id,
                    ScriptFont::EastAsian => p.language_id_fe,
                    ScriptFont::Complex => p.language_id_bidi,
                }
        },
        V::Border(line) => match p.border {
            Some(actual) => actual.line().is_some_and(|mut b| {
                b.shadow = false;
                b.frame = false;
                b == line
            }),
            None => line.style == litchi_doc::parts::pap::BorderStyle::None,
        },
        V::Shading(shade) => p.shading.and_then(|s| s.shading()).unwrap_or_default() == shade,
        _ => false,
    }
}

impl super::Assignment {
    fn needs_underline(&self) -> bool {
        !self
            .formats
            .iter()
            .any(|f| matches!(f, Format::Underline(_)))
    }

    pub(super) fn default_underline(&mut self) {
        if self.needs_underline()
            && self
                .formats
                .iter()
                .any(|f| matches!(f, Format::Character(CharacterValue::UnderlineColor(_))))
        {
            self.formats
                .insert(0, Format::Underline(UnderlineStyle::Single));
        }
    }

    pub(super) fn stage_run(
        &self,
        format: &Format,
        edit: &mut litchi_doc::Edit<'static>,
        span: impl Into<Span>,
        run: &litchi_doc::Run,
        props: &crate::Props<'_>,
        replay: bool,
    ) -> Result<()> {
        let span = span.into();
        let p = run.properties();
        let mut adjusted;
        let next = match format {
            Format::Character(CharacterValue::UnderlineColor(_))
                if !replay && !run.underline_specified() && self.needs_underline() =>
            {
                let single = CharacterValue::Underline(UnderlineStyle::Single);
                match span {
                    Span::Body(target) => edit.stage_character_value(target, single)?,
                    Span::Story(range) => edit.format_story_text(range, single)?,
                }
                format
            },
            Format::Fill(rgb) if p.shading.is_some() => {
                let mut shade = p.shading.and_then(|s| s.shading()).ok_or_else(|| {
                    unsupported("fill", "DOC cannot preserve this shading pattern")
                })?;
                shade.background_color = Some((*rgb).into());
                &Format::Character(CharacterValue::Shading(shade))
            },
            Format::Character(CharacterValue::Border(line)) if p.border.is_some() => {
                adjusted = *line;
                if let Some(b) = p.border {
                    adjusted.shadow = b.has_shadow;
                    adjusted.frame = b.has_frame;
                }
                &Format::Character(CharacterValue::Border(adjusted))
            },
            _ => format,
        };
        next.stage(edit, span, replay)
            .map_err(|error| format.named_error(error, props))
    }
}

impl Format {
    pub(super) fn named_error(&self, error: Error, props: &crate::Props<'_>) -> Error {
        match self {
            Self::Character(_) | Self::HighAnsi(_) | Self::Ascii(_) | Self::ScriptFont(..) => {
                self.shortcut_error(error, props)
            },
            _ => error,
        }
    }

    fn paragraph_property(&self) -> Option<CharacterValueProperty> {
        Some(match self {
            Self::Bold(_) => CharacterValueProperty::Bold,
            Self::Italic(_) => CharacterValueProperty::Italic,
            Self::Size(_) => CharacterValueProperty::Size,
            Self::Color(_) => CharacterValueProperty::Color,
            Self::Underline(_) => CharacterValueProperty::Underline,
            Self::Font(_) => CharacterValueProperty::Font,
            _ => return None,
        })
    }

    fn shortcut_error(&self, error: Error, props: &crate::Props<'_>) -> Error {
        let Some(key) = self.run_only_key().or_else(|| {
            self.paragraph_property()
                .map(CharacterValueProperty::wire_name)
        }) else {
            return error;
        };
        // A paragraph shortcut may encounter a field or a reference mark
        // after staging earlier runs. Name the key so warning mode can
        // discard that attempt and retry the other assignments.
        if matches!(
            error.code(),
            Code::UnsupportedCapability | Code::NotFound | Code::DocumentProtected
        ) {
            return refused(props, key, error.message());
        }
        error
    }
}

impl super::Target {
    // A paragraph-wide undo fragment cannot describe different original
    // values. Use the same per-run spans as the character shortcuts.
    pub(super) fn has_mixed_format(&self, doc: &litchi_doc::Document, formats: &[Format]) -> bool {
        let Self::Paragraph { runs, .. } = self else {
            return false;
        };
        formats
            .iter()
            .filter_map(Format::paragraph_property)
            .any(|property| {
                runs.windows(2)
                    .any(|pair| !property.same_direct(doc, &pair[0].0, &pair[1].0))
            })
    }
}

impl super::Assignment {
    /// A paragraph shortcut covers the text of each original run, excluding the mark.
    pub(super) fn format_runs(
        &self,
        view: &super::Node<'_>,
        edit: &mut litchi_doc::Edit<'static>,
        paragraph: litchi_core::Position,
        runs: &[(litchi_doc::Run, Option<String>)],
        props: &crate::Props<'_>,
    ) -> Result<usize> {
        let before = edit.changes()?.len();
        // The break of a preceding section has an offset, but is not a run here.
        let first = runs.first().and_then(|(run, _)| run.cp_range());
        let mut offset = match (first, view.native_paragraph()?) {
            (Some(run), Some(paragraph)) => paragraph
                .content_cp_range()
                .and_then(|range| run.start().checked_sub(range.start()))
                .ok_or_else(super::effect_target_error)?,
            _ => 0,
        };
        for (run, _) in runs {
            let len = run.cp_range().ok_or_else(super::effect_target_error)?.len();
            let end = offset
                .checked_add(len)
                .ok_or_else(super::effect_target_error)?;
            let span = TextTarget::BodySpan {
                paragraph,
                start: offset,
                end,
            };
            offset = end;
            let switching = self
                .formats
                .first()
                .is_some_and(|f| matches!(f, Format::Style(_)) && !f.holds(run, None, false));
            for format in &self.formats {
                if switching || !format.matches_saved(view.doc.reader()?, run)? {
                    self.stage_run(format, edit, span, run, props, false)
                        .map_err(|error| format.shortcut_error(error, props))?;
                }
            }
        }
        Ok(edit.changes()?.len() - before)
    }
}

// Some native refusals surface only when opening or publishing the edit.
// Keep parsing and resource errors intact in warning mode.
#[cold]
pub(super) fn target_error(props: &crate::Props<'_>, error: Error) -> Error {
    if !matches!(
        error.code(),
        Code::DocumentProtected | Code::UnsupportedCapability
    ) || error.property_wire().is_some()
    {
        return error;
    }
    for (key, _) in props.iter() {
        if spec::RUN_PROPS[spec::RUN_SCRIPT + 12..spec::RUN_SCRIPT + 24]
            .iter()
            .any(|entry| key.eq_ignore_ascii_case(entry.name))
            || key.eq_ignore_ascii_case("hidden")
            || error.code() == Code::DocumentProtected && key.eq_ignore_ascii_case("underline")
        {
            return unsupported(key.as_str(), error.message());
        }
    }
    error
}
