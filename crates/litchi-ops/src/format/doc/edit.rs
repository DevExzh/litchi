//! Unified DOC writes over the primary native body transaction
//! (`litchi_doc::Package::edit`).
//!
//! Targets resolve against the caller's immutable handle. One call stages
//! every selected operation into one native edit and publishes one commit:
//!
//! - `set` on `/body/p[N]`: text, paragraph layout, styles, and run formatting (`bold`, `italic`,
//!   `underline`, `size`, `color`, `font`) over the whole paragraph;
//! - `set` on `/body/p[N]/r[M]`: text, character style and run formatting;
//! - `add` and `remove` of ordinary body paragraphs and their runs,
//!   `move_to` and `swap` of paragraphs.
//!
//! A formatting key whose value every selected run already reads as is not
//! staged, so an assignment that changes nothing publishes the source handle
//! unchanged. Signed handles refuse before staging, and the native editor
//! refuses encrypted sources.

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position, VerticalPosition};
use litchi_doc::body_text::{
    CharacterEffect, CharacterProperty, CharacterValue, ParagraphValue, ScriptFont, TextTarget,
};
use litchi_doc::parts::chp::{CharacterPosition, HighlightColor, UnderlineStyle};

use super::metadata::Change;
use super::{Doc, Nav, Node, StepPatch, WriteCommit};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::{IntoProps, PropValue, Props};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::{Base, ColorContext, LengthSpec, Scalar, ValueType};

/// One formatting assignment of a `set` call.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Format {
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
    const fn is_effect(&self) -> bool {
        matches!(self, Self::Effect(..) | Self::Highlight(_))
    }

    fn run_only_key(&self) -> Option<&'static str> {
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

    fn font_names(&self) -> impl Iterator<Item = &str> {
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
    fn holds(&self, run: &litchi_doc::Run, font: Option<&str>, replay: bool) -> bool {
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
            Self::Fill(rgb) => super::node::run_fill(run) == Some(*rgb),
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
                    .unwrap_or(super::parts::DEFAULT_CHARACTER_STYLE)
                    == *istd
            },
        }
    }

    /// An effective font alone cannot prove that the replay preserved the
    /// stored modifiers. Check every slot, including those left inherited.
    fn matches_saved(&self, doc: &litchi_doc::Document, run: &litchi_doc::Run) -> Result<bool> {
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

    fn stage(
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

/// The parsed properties of one `set` call.
#[derive(Debug, Default)]
struct Assignment {
    text: Option<String>,
    formats: Vec<Format>,
    layout: Vec<ParagraphValue>,
    /// `style`, `styleId` or `styleName`: a paragraph style, by id or name.
    styles: Vec<String>,
    /// `rStyle`: a character style, by id or name.
    run_style: Option<String>,
}

impl Assignment {
    fn parse(props: &Props<'_>, replay: bool) -> Result<Self> {
        use super::spec::{RUN_PROPS, RUN_SCRIPT};
        let mut assignment = Self::default();
        let mut seen = [None; RUN_PROPS.len() - RUN_SCRIPT];
        for (key, value) in props.iter() {
            let name = key.as_str();
            if name.eq_ignore_ascii_case("text") {
                assignment.text = Some(
                    value
                        .as_text()
                        .ok_or_else(|| invalid("DOC text requires a text property value", "text"))?
                        .to_owned(),
                );
            } else if name.eq_ignore_ascii_case("bold") {
                assignment
                    .formats
                    .push(Format::Bold(boolean(value, "bold")?));
            } else if name.eq_ignore_ascii_case("italic") {
                assignment
                    .formats
                    .push(Format::Italic(boolean(value, "italic")?));
            } else if name.eq_ignore_ascii_case("underline") {
                assignment
                    .formats
                    .push(Format::Underline(underline(value)?));
            } else if name.eq_ignore_ascii_case("charSpacing") {
                assignment
                    .formats
                    .push(Format::Spacing(layout_twips(value, "charSpacing", true)?));
            } else if ["superscript", "subscript", "vertAlign"]
                .iter()
                .any(|k| name.eq_ignore_ascii_case(k))
            {
                use VerticalPosition as V;
                if assignment
                    .formats
                    .iter()
                    .any(|f| matches!(f, Format::Script(..)))
                {
                    return Err(invalid("specify only one vertical alignment", "vertAlign"));
                }
                let (position, enabled) = if name.eq_ignore_ascii_case("superscript") {
                    (V::Superscript, boolean(value, "superscript")?)
                } else if name.eq_ignore_ascii_case("subscript") {
                    (V::Subscript, boolean(value, "subscript")?)
                } else {
                    let token = super::marks_write::token(
                        value,
                        ValueType::Token(&super::spec::VERT_ALIGN),
                        "vertAlign",
                    )?;
                    (
                        match token {
                            "superscript" => V::Superscript,
                            "subscript" => V::Subscript,
                            _ => V::Normal,
                        },
                        true,
                    )
                };
                assignment.formats.push(Format::Script(position, enabled));
            } else if name.eq_ignore_ascii_case("size") {
                assignment.formats.push(Format::Size(size(value)?));
            } else if name.eq_ignore_ascii_case("color") {
                assignment.formats.push(Format::Color(color(value)?));
            } else if let Some((index, format)) = run_script(name, value)? {
                // Compare parsed values so equivalent spellings share one edit.
                let slot = match index {
                    10 => 0,  // direction and rtl
                    12 => 11, // shading and fill
                    _ => index,
                };
                let key = RUN_PROPS[RUN_SCRIPT + index].name;
                if let Some((previous, position)) = seen[slot] {
                    if assignment.formats[position] != format {
                        return Err(conflict(previous, key));
                    }
                    continue;
                }
                seen[slot] = Some((key, assignment.formats.len()));
                assignment.formats.push(format);
            } else if let Some(layout) = paragraph_value(name, value)? {
                assignment.layout.push(layout);
            } else if ["style", "styleId", "styleName"]
                .iter()
                .any(|key| name.eq_ignore_ascii_case(key))
            {
                assignment.styles.push(style_value(value, "style")?);
            } else if name.eq_ignore_ascii_case("rStyle") {
                assignment.run_style = Some(style_value(value, "rStyle")?);
            } else if name.eq_ignore_ascii_case("font") {
                if replay && let PropValue::List(names) = value {
                    let names: &[String; 5] = names.as_ref().try_into().map_err(|_length| {
                        invalid("DOC replay requires five font slots", "font")
                    })?;
                    if names.iter().all(String::is_empty) {
                        return Err(invalid(
                            "DOC replay needs at least one assigned font slot",
                            "font",
                        ));
                    }
                    assignment
                        .formats
                        .push(Format::FontSlots(Box::new(names.clone())));
                    continue;
                }
                let font = value
                    .as_text()
                    .filter(|font| !font.is_empty())
                    .ok_or_else(|| invalid("DOC font requires a non-empty font name", "font"))?;
                assignment.formats.push(Format::Font(font.to_owned()));
            } else if let Some(effect) = run_effect(name, value)? {
                assignment.formats.push(effect);
            } else {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the requested DOC property is not writable",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            }
        }
        if let Some((_, index)) = seen[7]
            && let Format::ScriptFont(ScriptFont::Latin, latin) = &assignment.formats[index]
            && assignment
                .formats
                .iter()
                .any(|f| matches!(f,Format::Font(name) if name!=latin))
        {
            return Err(conflict("font", "font.latin"));
        }
        if assignment.formats.iter().any(Format::is_effect) {
            // Turn off an incompatible effect before enabling another.
            assignment
                .formats
                .sort_by_key(|format| !matches!(format, Format::Effect(_, false)));
        }
        Ok(assignment)
    }

    // Paragraph direction and background belong to the PAPX. The same
    // keys on runs change only their character properties.
    fn paragraph_overrides(&mut self) {
        self.formats.retain(|format| {
            if let Format::Fill(rgb) = format {
                self.layout.push(ParagraphValue::Fill(*rgb));
                false
            } else if let Format::RightToLeft(rtl) = format {
                self.layout.push(ParagraphValue::Flag(
                    litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
                    *rtl,
                ));
                false
            } else {
                true
            }
        });
    }

    const fn len(&self) -> usize {
        self.formats.len()
            + self.layout.len()
            + if self.text.is_some() { 1 } else { 0 }
            + if self.styles.is_empty() { 0 } else { 1 }
            + if self.run_style.is_some() { 1 } else { 0 }
    }

    /// Resolve the style names against the document: a paragraph style
    /// becomes its index, a character style a [`Format::Style`].
    fn resolve_styles(&mut self, doc: &Doc) -> Result<Option<u16>> {
        if let Some(name) = self.run_style.take() {
            let istd = resolve_style(doc, &name, litchi_doc::parts::styles::StyleKind::Character)?;
            // sprmCIstd resets character formatting. Direct overrides must follow it.
            self.formats.insert(0, Format::Style(istd));
        }
        let Some((last, others)) = self.styles.split_last() else {
            return Ok(None);
        };
        let kind = litchi_doc::parts::styles::StyleKind::Paragraph;
        let selected = resolve_style(doc, last, kind)?;
        if !self.layout.is_empty() {
            for name in others {
                if resolve_style(doc, name, kind)? != selected {
                    return Err(invalid(
                        "DOC layout requires one unambiguous paragraph style",
                        "style",
                    ));
                }
            }
        }
        Ok(Some(selected))
    }

    fn stage_paragraph(
        &self,
        edit: &mut litchi_doc::Edit<'static>,
        position: Position,
        style: Option<u16>,
    ) -> Result<()> {
        match (style, self.layout.as_slice()) {
            (Some(istd), []) => edit.set_paragraph_style(position, istd)?,
            (Some(istd), values) => edit.set_paragraph_values_with_style(position, istd, values)?,
            (None, []) => {},
            (None, values) => edit.set_paragraph_values(position, values)?,
        }
        Ok(())
    }

    /// A mixed style assignment is accepted only if the serialized candidate
    /// resolves to the requested style, layout, text and character formatting.
    fn verify_paragraph(&self, doc: &Doc, position: Position, style: Option<u16>) -> Result<()> {
        let refused = || {
            Error::new(
                Code::UnsupportedCapability,
                "DOC could not preserve every requested style and formatting property",
            )
            .with_format(FileFormat::Doc)
        };
        let node = Node::paragraph(doc, position);
        let paragraph = node.native_paragraph()?.ok_or_else(refused)?;
        let properties = paragraph.properties();
        if style.is_some_and(|s| properties.style_index.unwrap_or(0) != s)
            || !ParagraphValue::matches_all(&self.layout, properties)
        {
            return Err(refused());
        }
        if !self.formats.is_empty() {
            let runs = paragraph.iter_runs();
            if runs.len() == 0 {
                return Err(refused());
            }
            let reader = doc.reader()?;
            for run in runs {
                for format in &self.formats {
                    if !format.matches_saved(reader, run)? {
                        return Err(refused());
                    }
                }
            }
        }
        if let Some(text) = &self.text
            && node.paragraph_text()?.as_deref()
                != Some(litchi_doc::parts::text::display_text_breaks(text).as_ref())
        {
            return Err(refused());
        }
        Ok(())
    }
}

pub(super) fn paragraph_value(name: &str, value: &PropValue<'_>) -> Result<Option<ParagraphValue>> {
    use litchi_doc::parts::pap::Justification;

    let setting = if name.eq_ignore_ascii_case("align") {
        let token =
            super::marks_write::token(value, ValueType::Token(&super::spec::ALIGNMENT), "align")?;
        let alignment = (0..=9)
            .filter_map(|code| Justification::try_from(code).ok())
            .find(|&j| super::spec::alignment_name(j) == token)
            .ok_or_else(|| invalid("unknown DOC paragraph alignment", "align"))?;
        ParagraphValue::Alignment(alignment)
    } else if name.eq_ignore_ascii_case("direction") {
        ParagraphValue::Flag(
            litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
            super::marks_write::token(
                value,
                ValueType::Token(&super::spec::DIRECTION),
                "direction",
            )? == "rtl",
        )
    } else if name.eq_ignore_ascii_case("fill") {
        ParagraphValue::Fill(fill(value)?)
    } else if name.eq_ignore_ascii_case("lineRule") {
        use litchi_doc::parts::pap::LineSpacingType;
        ParagraphValue::LineRule(match value.as_text() {
            Some("auto") => LineSpacingType::Multiple,
            Some("exact") => LineSpacingType::Exactly,
            Some("atLeast") => LineSpacingType::AtLeast,
            _ => {
                return Err(invalid(
                    "DOC line rule must be auto, exact or atLeast",
                    "lineRule",
                ));
            },
        })
    } else if name.eq_ignore_ascii_case("keepNext") {
        ParagraphValue::KeepNext(boolean(value, "keepNext")?)
    } else if name.eq_ignore_ascii_case("keepLines") {
        ParagraphValue::KeepLines(boolean(value, "keepLines")?)
    } else if name.eq_ignore_ascii_case("pageBreakBefore") {
        ParagraphValue::PageBreakBefore(boolean(value, "pageBreakBefore")?)
    } else if name.eq_ignore_ascii_case("indent") {
        ParagraphValue::LeftIndent(layout_twips(value, "indent", true)?)
    } else if name.eq_ignore_ascii_case("rightIndent") {
        ParagraphValue::RightIndent(layout_twips(value, "rightIndent", true)?)
    } else if name.eq_ignore_ascii_case("firstLineIndent") {
        ParagraphValue::FirstLineIndent(layout_twips(value, "firstLineIndent", true)?)
    } else if name.eq_ignore_ascii_case("hangingIndent") {
        ParagraphValue::FirstLineIndent(-layout_twips(value, "hangingIndent", false)?)
    } else if name.eq_ignore_ascii_case("outlineLvl") {
        let level = super::marks_write::int(value, "outlineLvl")?;
        if !(0..=9).contains(&level) {
            return Err(invalid(
                "DOC outline level must be between 0 and 9",
                "outlineLvl",
            ));
        }
        ParagraphValue::OutlineLevel(level as u8)
    } else if name.eq_ignore_ascii_case("spaceBefore") {
        ParagraphValue::SpaceBefore(layout_twips(value, "spaceBefore", false)?.unsigned_abs())
    } else if name.eq_ignore_ascii_case("spaceAfter") {
        ParagraphValue::SpaceAfter(layout_twips(value, "spaceAfter", false)?.unsigned_abs())
    } else {
        use super::spec::{FLAG_START, FLAGS, PARAGRAPH_PROPS};
        let Some((spec, &flag)) = PARAGRAPH_PROPS[FLAG_START..]
            .iter()
            .zip(FLAGS)
            .find(|(spec, _)| spec.name.eq_ignore_ascii_case(name))
        else {
            return Ok(None);
        };
        ParagraphValue::Flag(flag, boolean(value, spec.name)?)
    };
    Ok(Some(setting))
}

/// Check the authored decimal before the shared length parser rounds to
/// EMUs or twips. Removing insignificant zeros bounds the coefficient of
/// every representable DOC distance, even in scientific notation.
fn layout_emu(text: &str, signed: bool) -> Option<i64> {
    let text = text.trim();
    let number = text.trim_end_matches(|c: char| c.is_ascii_alphabetic());
    let unit = &text[number.len()..];
    let factor = match unit {
        "" if signed => 1,
        "" => 635,
        _ if unit.len() <= 3 => crate::value::Length::parse(&format!("1{unit}")).ok()?.emu(),
        _ => return None,
    };
    let (mantissa, exponent) = match number.trim().split_once(['e', 'E']) {
        Some((m, e)) => (m, e.parse::<i64>().ok()?),
        None => (number.trim(), 0),
    };
    let unsigned = mantissa.trim_start_matches(['-', '+']);
    let fraction = unsigned
        .split_once('.')
        .map_or(0, |(_, digits)| digits.len());
    let significant = unsigned.trim_end_matches(['0', '.']);
    if significant.is_empty() {
        return Some(0);
    }
    let zeros = unsigned[significant.len()..]
        .bytes()
        .filter(|&b| b == b'0')
        .count();
    let shift = exponent
        .checked_sub(i64::try_from(fraction).ok()?)?
        .checked_add(i64::try_from(zeros).ok()?)?;
    let coefficient = significant
        .bytes()
        .filter(|&b| b != b'.')
        .try_fold(0i128, |n, b| {
            n.checked_mul(10)?
                .checked_add(i128::from(char::from(b).to_digit(10)?))
        })?;
    let emu = coefficient.checked_mul(i128::from(factor))?;
    let scale = 10i128.checked_pow(u32::try_from(shift.unsigned_abs()).ok()?)?;
    let magnitude = if shift >= 0 {
        emu.checked_mul(scale)?
    } else if emu % scale == 0 {
        emu / scale
    } else {
        return None;
    };
    i64::try_from(if mantissa.starts_with('-') {
        -magnitude
    } else {
        magnitude
    })
    .ok()
}

/// Test the unscaled JSON decimal before it is rounded to a binary float.
pub(crate) fn integral_distance(text: &str) -> bool {
    layout_emu(text, true).is_some()
}

fn layout_twips(value: &PropValue<'_>, key: &'static str, signed: bool) -> Result<i16> {
    let spec = if signed {
        super::spec::SIGNED_POINTS
    } else {
        super::spec::SPACING
    };
    let bad = || {
        invalid(
            "DOC paragraph lengths require whole twips within 22 inches",
            key,
        )
    };
    let original = match value {
        PropValue::Text(text) => Some(layout_emu(text, signed).ok_or_else(bad)?),
        PropValue::Length(length) => Some(length.emu()),
        PropValue::Number(number) if number.fract() != 0.0 => return Err(bad()),
        _ => None,
    };
    value
        .with_coerced(ValueType::Length(spec), |parsed| {
            let Some(Scalar::Length(length)) = parsed else {
                return Err(invalid("DOC paragraph layout requires a length", key));
            };
            let emu = length.emu();
            let minimum = if signed { -31_680 } else { 0 };
            if original.is_some_and(|raw| raw != emu)
                || emu % 635 != 0
                || !(minimum..=31_680).contains(&(emu / 635))
            {
                return Err(bad());
            }
            i16::try_from(emu / 635).map_err(|_| bad())
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Doc))
}

fn style_value(value: &PropValue<'_>, key: &'static str) -> Result<String> {
    value
        .as_text()
        .filter(|name| !name.is_empty())
        .map(str::to_owned)
        .ok_or_else(|| invalid("DOC styles are named by a non-empty id or name", key))
}

/// The index of the style of `kind` named `name` (its id, its name or an
/// alternate name).
fn resolve_style(doc: &Doc, name: &str, kind: litchi_doc::parts::styles::StyleKind) -> Result<u16> {
    let not_found = || {
        Error::new(Code::NotFound, "the DOC stylesheet has no such style")
            .with_format(FileFormat::Doc)
            .with_suggestion("name a style listed under `/styles` by its id or name")
    };
    let istd = super::parts::find_style(doc, name).ok_or_else(not_found)?;
    let matches = doc
        .reader()?
        .stylesheet()
        .and_then(|sheet| sheet.get(istd))
        .is_some_and(|style| style.kind == kind);
    if !matches {
        return Err(Error::new(
            Code::InvalidValue,
            match kind {
                litchi_doc::parts::styles::StyleKind::Character => {
                    "`rStyle` names a character style"
                },
                _ => "a paragraph `style` names a paragraph style",
            },
        )
        .with_format(FileFormat::Doc));
    }
    Ok(istd)
}

fn conflict(first: &'static str, second: &'static str) -> Error {
    Error::new(
        Code::InvalidValue,
        format!("conflicting DOC assignments to `{first}` and `{second}`"),
    )
    .with_property_wire(second)
    .with_format(FileFormat::Doc)
}

fn invalid(message: &'static str, key: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_property_wire(key)
        .with_format(FileFormat::Doc)
}

/// Resolve every stored index before deciding how to represent a font.
/// Only an absent modifier can be represented by an empty slot.
fn font_slot_names(doc: &litchi_doc::Document, slots: [Option<u16>; 5]) -> Result<[&str; 5]> {
    let mut names = [""; 5];
    for (name, slot) in names.iter_mut().zip(slots) {
        if let Some(index) = slot {
            *name = doc
                .font_name(index)?
                .filter(|face| !face.is_empty())
                .ok_or_else(|| {
                    Error::new(
                        Code::UnsupportedCapability,
                        "DOC run font slot has no corresponding font record",
                    )
                    .with_format(FileFormat::Doc)
                    .with_property_wire("font")
                })?;
        }
    }
    Ok(names)
}

impl Node<'_> {
    /// Replace the single display name by the actual font assignments if
    /// they differ from the three modifiers implied by a legacy v2 name.
    pub(crate) fn dump_run_fonts(
        &self,
        props: &mut Props<'static>,
    ) -> Result<([Option<u16>; 5], bool)> {
        let Some(run) = self.run() else {
            return Ok(([None; 5], true));
        };
        let doc = self.doc.reader()?;
        let chp = run.properties();
        // A style can supply indexes for scripts whose direct records
        // are absent. Keep the ordinary best-effort name and report loss
        // instead of inventing direct assignments for those scripts.
        let Some(slots) = litchi_doc::writer::font_table::direct_font_slots(doc, run) else {
            return Ok((
                [
                    None,
                    chp.font_index,
                    chp.font_index_fe,
                    chp.font_index_other,
                    chp.font_index_bidi,
                ],
                true,
            ));
        };
        let names = font_slot_names(doc, slots)?;
        let loss = chp.symbol.is_some();
        let [legacy, ascii, east, other, complex] = slots;
        if loss
            || slots == [None; 5]
            || (legacy == ascii && ascii == other && east.is_none() && complex.is_none())
        {
            return Ok((slots, loss));
        }
        *props = std::mem::take(props)
            .into_iter()
            .filter(|(key, _)| key != "font")
            .collect();
        props.push(
            crate::Key::wire("font"),
            names.into_iter().map(str::to_owned).collect::<Vec<_>>(),
        );
        Ok((slots, loss))
    }
}

/// A single direct assignment to the text of a newly appended paragraph.
/// Other commands must see the published document before resolving paths.
pub(super) struct AppendedRun {
    pub(super) position: usize,
    pub(super) item: usize,
    formats: Vec<Format>,
}

impl AppendedRun {
    pub(super) fn plan(
        position: usize,
        item: usize,
        props: &Props<'_>,
        replay: bool,
    ) -> Option<Self> {
        if props.is_empty()
            || !props.iter().all(|(key, _)| {
                matches!(
                    key.as_str(),
                    "bold" | "italic" | "size" | "underline" | "color" | "font"
                ) || (replay && super::run_effect_key(key.as_str()))
            })
        {
            return None;
        }
        let formats = Assignment::parse(props, replay).ok()?.formats;
        Some(Self {
            position,
            item,
            formats,
        })
    }

    pub(super) fn font_names(&self) -> impl Iterator<Item = &str> {
        self.formats.iter().flat_map(Format::font_names)
    }

    pub(super) fn verify_overrides(&self, doc: &Doc) -> Result<()> {
        let mut selected = self
            .formats
            .iter()
            .filter(|format| {
                matches!(format, Format::Underline(_))
                    || format.run_only_key().is_some() && !format.is_effect()
            })
            .peekable();
        if selected.peek().is_some() {
            let node = Node::paragraph(doc, Position::new(self.position));
            let paragraph = node.native_paragraph()?.ok_or_else(effect_target_error)?;
            let run = paragraph
                .iter_runs()
                .next()
                .ok_or_else(effect_target_error)?;
            for format in selected {
                if !format.matches_saved(doc.reader()?, run)? {
                    return Err(effect_target_error());
                }
            }
        }
        Ok(())
    }

    pub(super) fn stage(
        &self,
        doc: &Doc,
        edit: &mut litchi_doc::Edit<'static>,
        replay: bool,
    ) -> Result<usize> {
        use crate::IntoTarget;
        let path = format!("/body/p[{}]/r[1]", self.position + 1);
        let targets = resolve_targets(doc, &path.as_str().into_target()?, 1, true)?;
        let target = &targets[0];
        let mut count = 0;
        for format in &self.formats {
            if format.is_effect() {
                let before = edit.changes()?.len();
                format.stage(edit, target.effect_target(doc)?, replay)?;
                count += usize::from(edit.changes()?.len() != before);
            } else if !target.holds(format, replay) {
                format.stage(edit, target.leaf(), replay)?;
                count += 1;
            }
        }
        Ok(count)
    }
}

/// A direct paragraph `bold` or `italic` assignment a coalesced body run
/// stages: the leaf property, the requested value, and
/// whether every run of the resolved paragraph already reads as it (the
/// isolated setter's no-op test).
pub(super) fn paragraph_toggle(
    node: &Node<'_>,
    key: &str,
    value: &PropValue<'_>,
    replay: bool,
) -> Result<Option<(CharacterProperty, bool, bool)>> {
    let (property, format) = if key.eq_ignore_ascii_case("bold") {
        let enabled = boolean(value, "bold")?;
        (CharacterProperty::Bold, Format::Bold(enabled))
    } else if key.eq_ignore_ascii_case("italic") {
        let enabled = boolean(value, "italic")?;
        (CharacterProperty::Italic, Format::Italic(enabled))
    } else {
        return Ok(None);
    };
    let enabled = matches!(format, Format::Bold(true) | Format::Italic(true));
    let Target::Paragraph { .. } = Target::of(node, false)? else {
        return Ok(None);
    };
    let holds = Target::of(node, true)?.holds(&format, replay);
    Ok(Some((property, enabled, holds)))
}

fn boolean(value: &PropValue<'_>, key: &'static str) -> Result<bool> {
    value
        .with_coerced(ValueType::Bool, |value| match value {
            Some(Scalar::Bool(value)) => Ok(value),
            _ => Err(invalid("DOC formatting requires a boolean", key)),
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Doc))
}

fn fill(value: &PropValue<'_>) -> Result<[u8; 3]> {
    color(value)
        .map_err(|e| e.with_property_wire("fill"))?
        .ok_or_else(|| invalid("DOC fill requires opaque RGB", "fill"))
}

fn run_script(name: &str, value: &PropValue<'_>) -> Result<Option<(usize, Format)>> {
    use super::spec::{RUN_PROPS, RUN_SCRIPT};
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
            u16::try_from(super::marks_write::int(value, key)?)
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
        10 => Format::RightToLeft(super::marks_write::token(value, spec.ty, key)? == "rtl"),
        _ => return Ok(None),
    };
    Ok(Some((index, format)))
}

fn run_effect(name: &str, value: &PropValue<'_>) -> Result<Option<Format>> {
    use CharacterEffect as E;
    use HighlightColor as H;
    if name.eq_ignore_ascii_case("highlight") {
        return value
            .with_coerced(ValueType::Token(&super::spec::HIGHLIGHT), |value| {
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
                .find(|&color| super::parts::highlight(color) == token)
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

fn underline(value: &PropValue<'_>) -> Result<UnderlineStyle> {
    value
        .with_coerced(
            ValueType::Token(&super::spec::UNDERLINE),
            |value| match value {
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
            },
        )
        .map_err(|error| {
            error
                .with_property_wire("underline")
                .with_format(FileFormat::Doc)
        })
}

fn size(value: &PropValue<'_>) -> Result<u16> {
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

fn color(value: &PropValue<'_>) -> Result<Option<[u8; 3]>> {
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

/// One resolved write target.
#[derive(Debug, Clone)]
enum Target {
    Paragraph {
        position: Position,
        /// The formatting of each run, read when the assignment formats.
        runs: Vec<(litchi_doc::Run, Option<String>)>,
    },
    Run {
        paragraph: Position,
        start: u32,
        end: u32,
        run: Box<litchi_doc::Run>,
        font: Option<String>,
    },
}

impl Target {
    fn of(node: &Node<'_>, read_runs: bool) -> Result<Self> {
        if let Some(position) = node.paragraph_position() {
            let mut runs = Vec::new();
            if read_runs && let Some(paragraph) = node.native_paragraph()? {
                for run in paragraph.runs()? {
                    let font = font_name(node.doc, &run)?;
                    runs.push((run, font));
                }
            }
            return Ok(Self::Paragraph { position, runs });
        }
        if let (Some((paragraph, start, end)), Some(run)) = (node.body_run(), node.run()) {
            return Ok(Self::Run {
                paragraph,
                start,
                end,
                font: font_name(node.doc, run)?,
                run: Box::new(run.clone()),
            });
        }
        Err(Error::new(
            Code::UnsupportedCapability,
            "DOC writes target ordinary main-story paragraphs and their runs",
        )
        .with_format(FileFormat::Doc)
        .with_suggestion("select `/body/p[N]` or `/body/p[N]/r[M]`"))
    }

    const fn order(&self) -> (usize, u32) {
        match self {
            Self::Paragraph { position, .. } => (position.get(), 0),
            Self::Run {
                paragraph, start, ..
            } => (paragraph.get(), *start),
        }
    }

    const fn leaf(&self) -> TextTarget {
        match self {
            Self::Paragraph { position, .. } => TextTarget::body_paragraph(*position),
            Self::Run {
                paragraph,
                start,
                end,
                ..
            } => TextTarget::BodySpan {
                paragraph: *paragraph,
                start: *start,
                end: *end,
            },
        }
    }

    /// The view includes standalone section marks. Translate to the native
    /// editor's CR-terminated slots, keeping the original position for readback.
    fn effect_target(&self, doc: &Doc) -> Result<TextTarget> {
        let Self::Run {
            paragraph,
            start,
            end,
            ..
        } = self
        else {
            return Err(effect_target_error());
        };
        Ok(TextTarget::BodySpan {
            paragraph: doc.edit_position(*paragraph)?,
            start: *start,
            end: *end,
        })
    }

    /// CHPX edits can join adjacent runs. Verify coverage of the saved CP
    /// interval, accounting for earlier replacements in the same selection.
    fn verify_run(
        &self,
        doc: &Doc,
        formats: &[Format],
        replay: bool,
        replacement: Option<u32>,
        shift: &mut i64,
    ) -> Result<()> {
        let Self::Run { paragraph, run, .. } = self else {
            return Err(effect_target_error());
        };
        let expected = run.cp_range().ok_or_else(effect_target_error)?;
        let node = Node::paragraph(doc, *paragraph);
        let native = node.native_paragraph()?.ok_or_else(effect_target_error)?;
        let mut cursor = u32::try_from(i64::from(expected.start()) + *shift)
            .map_err(|_| effect_target_error())?;
        let len = replacement.unwrap_or(expected.len());
        let end = cursor.checked_add(len).ok_or_else(effect_target_error)?;
        *shift += i64::from(len) - i64::from(expected.len());
        for actual in native.iter_runs() {
            let range = actual.cp_range().ok_or_else(effect_target_error)?;
            if range.end() <= cursor || range.start() >= end {
                continue;
            }
            if range.start() > cursor {
                return Err(effect_target_error());
            }
            for format in formats {
                let matches = if format.is_effect() {
                    format.holds(actual, None, replay)
                } else {
                    format.matches_saved(doc.reader()?, actual)?
                };
                if !matches {
                    return Err(effect_target_error());
                }
            }
            cursor = range.end().min(end);
        }
        if cursor != end {
            return Err(effect_target_error());
        }
        Ok(())
    }

    /// Whether every run of the target already reads as `format`.
    fn holds(&self, format: &Format, replay: bool) -> bool {
        match self {
            Self::Paragraph { runs, .. } => {
                !runs.is_empty()
                    && runs
                        .iter()
                        .all(|(run, font)| format.holds(run, font.as_deref(), replay))
            },
            Self::Run { run, font, .. } => format.holds(run, font.as_deref(), replay),
        }
    }
}

fn effect_target_error() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "DOC run effects require an ordinary body run with stable text and formatting",
    )
    .with_format(FileFormat::Doc)
}

fn font_name(doc: &Doc, run: &litchi_doc::Run) -> Result<Option<String>> {
    Ok(match run.font_index() {
        Some(ftc) => doc.reader()?.font_name(ftc)?.map(str::to_owned),
        None => None,
    })
}

/// Resolve a path or scoped query to write targets, deduplicated.
fn resolve_targets(
    doc: &Doc,
    target: &TargetArg<'_>,
    maximum: usize,
    read_runs: bool,
) -> Result<Vec<Target>> {
    let mut targets: Vec<Target> = Vec::new();
    let mut push = |node: &Node<'_>| -> Result<()> {
        let target = Target::of(node, read_runs)?;
        if targets.iter().any(|seen| {
            seen.order() == target.order()
                && std::mem::discriminant(seen) == std::mem::discriminant(&target)
        }) {
            return Ok(());
        }
        if targets.len() >= maximum {
            return Err(TransactionError::Limit {
                kind: LimitKind::ExpandedTargets,
                observed: targets.len().checked_add(1).unwrap_or(usize::MAX),
                maximum,
            }
            .into());
        }
        targets
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        targets.push(target);
        Ok(())
    };
    if let Some(path) = target.path() {
        push(&crate::path::resolve::get(&Nav::new(doc), path)?)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(doc), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(Error::new(
                Code::InvalidSelector,
                "the DOC mutation selector contains an unsupported predicate",
            )
            .with_format(FileFormat::Doc));
        }
        for node in walk {
            push(&node?)?;
        }
    }
    if targets.is_empty() {
        return Err(Error::new(
            Code::ZeroMatches,
            "the DOC mutation selector matched no paragraph or run",
        )
        .with_format(FileFormat::Doc));
    }
    let paragraphs = targets
        .iter()
        .filter(|target| matches!(target, Target::Paragraph { .. }))
        .count();
    if paragraphs != 0 && paragraphs != targets.len() {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "one DOC write selects either paragraphs or runs, not both",
        )
        .with_format(FileFormat::Doc));
    }
    // Later spans first, so a run's text change never moves a span staged
    // after it.
    targets.sort_by_key(|target| std::cmp::Reverse(target.order()));
    Ok(targets)
}

fn limit(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(TransactionError::Limit {
            kind,
            observed,
            maximum,
        }
        .into());
    }
    Ok(())
}

impl Doc {
    /// The retained native owner, or the typed refusal for a released one.
    fn edit_source(&self) -> Result<litchi_doc::Package> {
        self.editable_package_for_write()?.ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "the DOC document was opened without retaining its source for editing",
            )
            .with_format(FileFormat::Doc)
            .with_suggestion("reopen the document without `OpenOptions::retain_source(false)`")
        })
    }

    pub(super) fn native_edit(&self, limits: &SemanticLimits) -> Result<litchi_doc::Edit<'static>> {
        self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
        let source_bytes = self
            .retained_source_len()
            .map_or(0, |bytes| usize::try_from(bytes).unwrap_or(usize::MAX));
        Ok(self.edit_source()?.edit_with_options(super::edit_options(
            super::body_transaction_limits_with_source(
                *limits,
                source_bytes,
                limits.max_snapshot_bytes(),
            ),
        ))?)
    }

    /// Commit a staged native edit into a write step. An edit that changed
    /// no byte keeps this handle.
    pub(super) fn publish(
        &self,
        edit: litchi_doc::Edit<'static>,
        operations: usize,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let commit = edit.commit()?;
        let changed = commit.diagnostics().changed();
        let staged_snapshot_bytes = super::patch_snapshot_bytes(commit.patch());
        limit(
            LimitKind::SnapshotBytes,
            staged_snapshot_bytes,
            limits.max_snapshot_bytes(),
        )?;
        if changed && self.signature() == super::Signature::Signed {
            return Err(super::signature::refusal(FileFormat::Doc));
        }
        let (package, patch) = if !changed && self.signature() == super::Signature::Signed {
            // The staged editor intentionally uses an unsigned private copy.
            // Rebuild an identity patch over the retained signed package so
            // native replay sees the same physical base as the facade.
            let original = self.original_package_for_noop()?;
            self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
            original.edit()?.commit()?.into_parts()
        } else {
            commit.into_parts()
        };
        let snapshot_bytes = staged_snapshot_bytes.max(super::patch_snapshot_bytes(&patch));
        limit(
            LimitKind::SnapshotBytes,
            snapshot_bytes,
            limits.max_snapshot_bytes(),
        )?;
        Ok(WriteCommit {
            before: self.clone(),
            after: if changed {
                self.with_package(package)
            } else {
                self.clone()
            },
            patch: StepPatch::Primary(patch),
            operations,
            snapshot_bytes,
        })
    }

    pub(crate) fn initialize_fonts(
        &self,
        data: &str,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        use base64::{Engine, engine::general_purpose::STANDARD};
        self.check_source_for_write()?;
        limit(
            LimitKind::StagedBytes,
            data.len(),
            limits.max_staged_bytes(),
        )?;
        if !self.is_replay_template()? {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "DOC font records require a blank DOC replay target",
            )
            .with_format(FileFormat::Doc));
        }
        let bytes = STANDARD
            .decode(data)
            .map_err(|_error| invalid("DOC font records must be base64", "docFonts"))?;
        let mut edit = self.native_edit(limits)?;
        edit.initialize_font_table(&bytes)?;
        let candidate = self.publish(edit, 1, limits)?;
        self.check_source_for_write()?;
        Ok(candidate)
    }

    /// Apply `props` to the selected paragraphs or runs in one native edit.
    pub(crate) fn set_with_limits<'p, 'v>(
        &self,
        target: TargetArg<'p>,
        props: impl IntoProps<'v>,
        limits: &SemanticLimits,
        replay: bool,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let result = (|| -> Result<WriteCommit> {
            let props = Props::from_props(props)?;
            if crate::format::ole_metadata::is_target(&target) {
                return self.edit_metadata(Change::Properties(&props), limits);
            }
            if let Some(commit) = self.set_equation(&target, &props, limits)? {
                return Ok(commit);
            }
            if let Some(commit) = self.set_mark(&target, &props, limits)? {
                return Ok(commit);
            }
            if replay {
                let bytes = props.iter().fold(0usize, |sum, (_, value)| match value {
                    PropValue::List(values) => values
                        .iter()
                        .fold(sum, |n, value| n.saturating_add(value.len())),
                    _ => sum,
                });
                limit(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
            }
            let mut assignment = Assignment::parse(&props, replay)?;
            if assignment.len() == 0 {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a DOC write needs at least one property",
                )
                .with_format(FileFormat::Doc));
            }
            let paragraph_style = assignment.resolve_styles(self)?;
            let mut targets = resolve_targets(
                self,
                &target,
                limits.max_expanded_targets(),
                !assignment.formats.is_empty() && paragraph_style.is_none(),
            )?;
            if matches!(targets.first(), Some(Target::Paragraph { .. })) {
                if props
                    .iter()
                    .any(|(key, _)| key.eq_ignore_ascii_case("shading"))
                {
                    return Err(effect_target_error());
                }
                assignment.paragraph_overrides();
            }
            let run_key = assignment.formats.iter().find_map(Format::run_only_key);
            if let Some(key) = run_key {
                if matches!(targets.first(), Some(Target::Paragraph { .. })) {
                    return Err(Error::new(
                        Code::UnsupportedCapability,
                        format!("DOC `{key}` requires a run target"),
                    )
                    .with_property_wire(key)
                    .with_format(FileFormat::Doc));
                }
                if assignment.text.is_some() {
                    return Err(Error::new(
                        Code::UnsupportedCapability,
                        format!("set DOC `text` and `{key}` separately"),
                    )
                    .with_property_wire(key)
                    .with_format(FileFormat::Doc));
                }
            }
            let effects = run_key.is_some();
            // Identical direct sprmCKul bytes can be masked by a later
            // sprmCIstd or reset. Check effective formatting even on a no-op.
            let underline = assignment
                .formats
                .iter()
                .find(|f| matches!(f, Format::Underline(_)))
                .map(std::slice::from_ref);
            let run_style = assignment.formats.first().filter(|f| {
                matches!(f, Format::Style(_))
                    && assignment.formats.len() > 1
                    && matches!(targets.first(), Some(Target::Run { .. }))
            });
            let mixed_style = paragraph_style.filter(|_| !assignment.formats.is_empty());
            // Keep the original view positions even when the editor omits
            // section marks from its paragraph numbering.
            let mut view_positions = Vec::new();
            if !assignment.layout.is_empty() || mixed_style.is_some() {
                // CR-terminated edit slots exclude section marks. Resolve once,
                // including for styles and text in the same assignment.
                for target in &mut targets {
                    let Target::Paragraph { position, .. } = target else {
                        return Err(Error::new(
                            Code::UnsupportedCapability,
                            "DOC paragraph layout requires an ordinary main-story paragraph",
                        )
                        .with_format(FileFormat::Doc));
                    };
                    if mixed_style.is_some() || underline.is_some() {
                        view_positions.push(*position);
                    }
                    *position = self.edit_position(*position)?;
                }
            }
            if paragraph_style.is_some()
                && targets
                    .iter()
                    .any(|target| !matches!(target, Target::Paragraph { .. }))
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "a DOC paragraph style applies to paragraphs; set `rStyle` on runs",
                )
                .with_property_wire("style")
                .with_format(FileFormat::Doc));
            }
            limit(
                LimitKind::Operations,
                targets.len().saturating_mul(assignment.len()),
                limits.max_operations(),
            )?;
            if let Some(text) = &assignment.text {
                limit(
                    LimitKind::StagedBytes,
                    text.len().saturating_mul(targets.len()),
                    limits.max_staged_bytes(),
                )?;
            }
            if let Some(style) = mixed_style {
                // Evaluate inherited character values after the style cascade.
                // This private candidate is dropped before staging the single
                // reversible edit on the caller's original source.
                let mut preview = self.native_edit(limits)?;
                for target in &targets {
                    if let Target::Paragraph { position, .. } = target {
                        assignment.stage_paragraph(&mut preview, *position, Some(style))?;
                        for format in &assignment.formats {
                            if matches!(format, Format::Style(_)) {
                                format.stage(&mut preview, target.leaf(), replay)?;
                            }
                        }
                    }
                }
                let proposed = self.publish(preview, targets.len(), limits)?;
                for (target, &view) in targets.iter_mut().zip(&view_positions) {
                    if let Target::Paragraph { runs, .. } = target
                        && let Target::Paragraph {
                            runs: effective, ..
                        } = Target::of(&Node::paragraph(&proposed.after, view), true)?
                    {
                        *runs = effective;
                    }
                }
            }
            let mut edit = self.native_edit(limits)?;
            let mut operations = 0usize;
            if replay {
                let names = assignment
                    .formats
                    .iter()
                    .flat_map(Format::font_names)
                    .collect::<Vec<_>>();
                operations += usize::from(edit.register_fonts(&names)?);
            }
            for target in &targets {
                // A matching value might be inherited from the outgoing style.
                let switching_style = run_style.is_some_and(|style| !target.holds(style, replay));
                let leaf = if effects {
                    target.effect_target(self)?
                } else {
                    target.leaf()
                };
                for format in &assignment.formats {
                    // The native effect check also validates the CP span and
                    // style cascade for equal assignments on sensitive text.
                    if format.is_effect() {
                        let before = edit.changes()?.len();
                        format.stage(&mut edit, leaf, replay)?;
                        operations += usize::from(edit.changes()?.len() != before);
                        continue;
                    }
                    if let (Format::Fill(_), Target::Run { run, .. }) = (format, target)
                        && run.properties().shading.is_some()
                        && super::node::run_fill(run).is_none()
                    {
                        return Err(Error::new(
                            Code::UnsupportedCapability,
                            "DOC plain fills cannot replace patterned shading",
                        )
                        .with_property_wire("fill")
                        .with_format(FileFormat::Doc));
                    }
                    if !switching_style
                        && let (Format::ScriptFont(..), Target::Run { run, .. }) = (format, target)
                        && format.matches_saved(self.reader()?, run)?
                    {
                        continue;
                    }
                    if !switching_style
                        && target.holds(format, replay)
                        && !(mixed_style.is_some() && matches!(format, Format::Style(_)))
                    {
                        continue;
                    }
                    format.stage(&mut edit, leaf, replay)?;
                    operations += 1;
                }
                if let Target::Paragraph { position, .. } = target {
                    assignment.stage_paragraph(&mut edit, *position, paragraph_style)?;
                    operations += assignment.layout.len() + usize::from(paragraph_style.is_some());
                }
                if let Some(text) = &assignment.text {
                    match target {
                        Target::Paragraph { position, .. } => {
                            let slot = if assignment.layout.is_empty() && mixed_style.is_none() {
                                self.edit_position(*position)?
                            } else {
                                *position
                            };
                            edit.replace_displayed_paragraph(slot, text)?;
                            operations += 1;
                        },
                        Target::Run { run, .. } => {
                            if run.text()? != text {
                                edit.replace_text(target.leaf(), text)?;
                                operations += 1;
                            }
                        },
                    }
                }
            }
            let candidate = self.publish(edit, operations, limits)?;
            if effects || run_style.is_some() || mixed_style.is_some() || underline.is_some() {
                let mut shift = 0;
                let replacement = assignment
                    .text
                    .as_ref()
                    .map(|text| u32::try_from(text.encode_utf16().count()))
                    .transpose()
                    .map_err(|_| effect_target_error())?;
                // Targets were staged last-to-first. Check in document order.
                for (i, target) in targets.iter().enumerate().rev() {
                    match target {
                        Target::Paragraph { position, .. } => assignment.verify_paragraph(
                            &candidate.after,
                            view_positions.get(i).copied().unwrap_or(*position),
                            mixed_style,
                        )?,
                        Target::Run { .. } => {
                            let formats = if effects || run_style.is_some() {
                                &assignment.formats
                            } else {
                                underline.unwrap_or_default()
                            };
                            target.verify_run(
                                &candidate.after,
                                formats,
                                replay,
                                replacement,
                                &mut shift,
                            )?;
                        },
                    }
                }
            }
            Ok(candidate)
        })();
        self.check_source_for_write()?;
        result
    }

    /// [`Self::add_with_limits`] under the default semantic limits.
    pub(crate) fn add<'p, 'n>(
        &self,
        parent: PathArg<'p>,
        node: NewNode<'n>,
    ) -> Result<(WriteCommit, Path<'static>)> {
        self.add_with_limits(parent, node, &SemanticLimits::default())
    }

    /// [`Self::remove_with_limits`] under the default semantic limits.
    pub(crate) fn remove<'p>(&self, target: TargetArg<'p>) -> Result<WriteCommit> {
        self.remove_with_limits(target, &SemanticLimits::default())
    }

    /// [`Self::move_to_with_limits`] under the default semantic limits.
    pub(crate) fn move_to<'p, 'q>(
        &self,
        path: PathArg<'p>,
        placement: Placement<'q>,
    ) -> Result<WriteCommit> {
        self.move_to_with_limits(path, placement, &SemanticLimits::default())
    }

    /// [`Self::swap_with_limits`] under the default semantic limits.
    pub(crate) fn swap<'p, 'q>(
        &self,
        left: PathArg<'p>,
        right: PathArg<'q>,
    ) -> Result<WriteCommit> {
        self.swap_with_limits(left, right, &SemanticLimits::default())
    }

    /// Insert a paragraph, run or supported inline element.
    pub(crate) fn add_with_limits<'p, 'n>(
        &self,
        parent: PathArg<'p>,
        node: NewNode<'n>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        self.check_source()?;
        let result = (|| {
            let nav = Nav::new(self);
            let parent = crate::path::resolve::get(&nav, &parent)?;
            if let Some(added) = self.add_equation(&parent, &node, limits)? {
                return Ok(added);
            }
            if let Some(added) = self.add_mark(&parent, &node, limits)? {
                return Ok(added);
            }
            let kind = node.kind_name();
            if kind.eq_ignore_ascii_case("r") || kind.eq_ignore_ascii_case("run") {
                return self.add_run(&parent, &node, limits);
            }
            if !kind.eq_ignore_ascii_case("p") && !kind.eq_ignore_ascii_case("paragraph") {
                return Err(Error::new(
                    Code::UnsupportedElement,
                    "unsupported DOC element for addition",
                )
                .with_format(FileFormat::Doc));
            }
            if parent.element_kind() != super::spec::Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "DOC paragraphs can only be added directly under the body",
                )
                .with_format(FileFormat::Doc));
            }
            if node
                .props()
                .iter()
                .any(|(k, _)| !k.eq_ignore_ascii_case("text"))
            {
                let count = self.body_paragraph_count()?;
                let position = add_position(&nav, count, node.placement())?;
                return self.add_formatted(position, count, node.props(), limits);
            }
            let text = add_text(node.props())?;
            let count = self.body_paragraph_count()?;
            let position = add_position(&nav, count, node.placement())?;
            limit(LimitKind::Operations, 1, limits.max_operations())?;
            limit(
                LimitKind::StagedBytes,
                text.len(),
                limits.max_staged_bytes(),
            )?;
            let mut edit = self.native_edit(limits)?;
            edit.insert_paragraph(Position::new(position), text)?;
            Ok((self.publish(edit, 1, limits)?, paragraph_path(position)))
        })();
        self.check_source()?;
        result
    }

    fn add_run(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        let view = parent.paragraph_position().ok_or_else(|| {
            Error::new(
                Code::UnsupportedType,
                "add a DOC run to an ordinary body paragraph",
            )
            .with_format(FileFormat::Doc)
        })?;
        let paragraph = self.edit_position(view)?;
        limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        limit(
            LimitKind::Operations,
            node.props().len(),
            limits.max_operations(),
        )?;
        let mut staged = 0usize;
        for (key, value) in node.props().iter() {
            if !super::spec::RUN_PROPS
                .iter()
                .any(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "unsupported DOC run addition property",
                )
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Doc));
            }
            staged = staged.saturating_add(value.as_text().map_or(0, str::len));
        }
        limit(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        let mut assignment = Assignment::parse(node.props(), false)?;
        // A character style precedes direct overrides in the CHPX.
        if let Some(name) = assignment.run_style.take() {
            let istd = resolve_style(self, &name, litchi_doc::parts::styles::StyleKind::Character)?;
            assignment.formats.insert(0, Format::Style(istd));
        }
        let text = assignment
            .text
            .as_deref()
            .filter(|s| !s.is_empty())
            .ok_or_else(|| invalid("an added DOC run needs non-empty text", "text"))?;
        let native = parent.native_paragraph()?.ok_or_else(effect_target_error)?;
        let content = native.content_cp_range().ok_or_else(effect_target_error)?;
        let start = run_offset(self, view, native, content, node.placement())?;
        let end = u32::try_from(text.encode_utf16().count())
            .ok()
            .and_then(|count| start.checked_add(count))
            .ok_or_else(effect_target_error)?;
        let mut edit = self.native_edit(limits)?;
        edit.insert_run(paragraph, start, text)?;
        let span = TextTarget::BodySpan {
            paragraph,
            start,
            end,
        };
        for format in &assignment.formats {
            format.stage(&mut edit, span, false)?;
        }
        let candidate = self.publish(edit, assignment.len(), limits)?;

        // Equal neighbours coalesce. Return the saved run enclosing the
        // inserted range, even when its ordinal differs from the requested one.
        let reader = candidate.after.reader()?;
        let saved = reader
            .body_paragraph(view)?
            .ok_or_else(effect_target_error)?;
        let added = litchi_doc::CpRange::new(
            content
                .start()
                .checked_add(start)
                .ok_or_else(effect_target_error)?,
            content
                .start()
                .checked_add(end)
                .ok_or_else(effect_target_error)?,
        )
        .ok_or_else(effect_target_error)?;
        let (index, run) = saved
            .iter_runs()
            .enumerate()
            .find(|(_, run)| run.cp_range().is_some_and(|range| range.encloses(added)))
            .ok_or_else(effect_target_error)?;
        if reader.text_in_range(added) != text {
            return Err(effect_target_error());
        }
        for format in &assignment.formats {
            if !format.matches_saved(reader, run)? {
                return Err(effect_target_error());
            }
        }
        let path = super::marks_write::paragraph_child_path(view.get(), "r", index);
        Ok((candidate, path))
    }

    /// Insertion and both formatting groups belong to one reversible edit.
    /// A new paragraph inherits its neighbour's layout and mark formatting.
    fn add_formatted(
        &self,
        position: usize,
        count: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        for (key, _) in props.iter() {
            if !super::spec::PARAGRAPH_PROPS
                .iter()
                .any(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "unsupported DOC paragraph addition property",
                )
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Doc));
            }
        }
        let mut assignment = Assignment::parse(props, false)?;
        assignment.paragraph_overrides();
        let style = assignment.resolve_styles(self)?;
        let text = assignment.text.as_deref().unwrap_or_default();
        if text.is_empty() && !assignment.formats.is_empty() {
            return Err(invalid(
                "character formatting on an added DOC paragraph requires non-empty text",
                "text",
            ));
        }
        let operations = assignment.len() + usize::from(assignment.text.is_none());
        limit(LimitKind::Operations, operations, limits.max_operations())?;
        limit(
            LimitKind::StagedBytes,
            text.len(),
            limits.max_staged_bytes(),
        )?;
        let mut edit = self.native_edit(limits)?;
        let view = Position::new(position);
        // A standalone section mark occupies a view position but no edit slot.
        let slot = if position == count && position > 0 {
            Position::new(self.edit_position(Position::new(position - 1))?.get() + 1)
        } else {
            self.edit_position(view)?
        };
        edit.insert_paragraph(slot, text)?;
        assignment.stage_paragraph(&mut edit, slot, style)?;
        if !assignment.formats.is_empty() {
            let span = TextTarget::BodySpan {
                paragraph: slot,
                start: 0,
                end: u32::try_from(text.encode_utf16().count())
                    .map_err(|_| invalid("DOC text is too long", "text"))?,
            };
            for format in &assignment.formats {
                format.stage(&mut edit, span, false)?;
            }
        }
        let candidate = self.publish(edit, operations, limits)?;
        assignment.verify_paragraph(&candidate.after, view, style)?;
        Ok((candidate, paragraph_path(position)))
    }

    pub(crate) fn is_print_target(target: &TargetArg<'_>) -> bool {
        target.path().is_some_and(|target| {
            let path = target.path();
            path.is_absolute()
                && matches!(path.steps(), [metadata, print]
                    if metadata.name().eq_ignore_ascii_case(crate::format::ole_metadata::SEGMENT)
                        && print.name().eq_ignore_ascii_case("print")
                        && metadata.predicates().is_empty()
                        && print.predicates().is_empty())
        })
    }

    /// Remove printer records, the selected paragraphs, or the text of the selected runs.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        target: TargetArg<'p>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source()?;
        let result = (|| {
            if Self::is_print_target(&target) {
                limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
                return self.edit_metadata(Change::RemovePrint, limits);
            }
            if let Some(commit) = self.remove_equation(&target, limits)? {
                return Ok(commit);
            }
            if let Some(commit) = self.remove_mark(&target, limits)? {
                return Ok(commit);
            }
            let targets = resolve_targets(self, &target, limits.max_expanded_targets(), false)?;
            limit(
                LimitKind::Operations,
                targets.len(),
                limits.max_operations(),
            )?;
            let mut edit = self.native_edit(limits)?;
            for target in &targets {
                match target {
                    Target::Paragraph { position, .. } => edit.remove_paragraph(*position)?,
                    Target::Run { .. } => edit.replace_text(target.leaf(), "")?,
                }
            }
            self.publish(edit, targets.len(), limits)
        })();
        self.check_source()?;
        result
    }

    /// Move one ordinary paragraph.
    pub(crate) fn move_to_with_limits<'p, 'q>(
        &self,
        path: PathArg<'p>,
        placement: Placement<'q>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source()?;
        let result = (|| {
            let nav = Nav::new(self);
            let from = paragraph_position(&crate::path::resolve::get(&nav, &path)?)?;
            let count = self.body_paragraph_count()?;
            let to = move_destination(&nav, from, count, &placement)?;
            limit(LimitKind::Operations, 1, limits.max_operations())?;
            let mut edit = self.native_edit(limits)?;
            edit.move_paragraph(Position::new(from), Position::new(to))?;
            self.publish(edit, 1, limits)
        })();
        self.check_source()?;
        result
    }

    /// Exchange two ordinary paragraphs, each keeping its runs and paragraph
    /// formatting.
    pub(crate) fn swap_with_limits<'p, 'q>(
        &self,
        left: PathArg<'p>,
        right: PathArg<'q>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source()?;
        let result = (|| {
            let nav = Nav::new(self);
            let left = paragraph_position(&crate::path::resolve::get(&nav, &left)?)?;
            let right = paragraph_position(&crate::path::resolve::get(&nav, &right)?)?;
            let (first, second) = (left.min(right), left.max(right));
            limit(LimitKind::Operations, 2, limits.max_operations())?;
            let mut edit = self.native_edit(limits)?;
            if first != second {
                edit.move_paragraph(Position::new(second), Position::new(first))?;
                edit.move_paragraph(Position::new(first + 1), Position::new(second))?;
            }
            self.publish(edit, 2, limits)
        })();
        self.check_source()?;
        result
    }
}

pub(super) fn add_text<'a>(props: &'a Props<'_>) -> Result<&'a str> {
    let mut text = "";
    for (key, value) in props.iter() {
        if !key.eq_ignore_ascii_case("text") {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "DOC paragraph additions accept a `text` property only",
            )
            .with_property_wire(key.as_str().to_owned())
            .with_format(FileFormat::Doc));
        }
        text = value
            .as_text()
            .ok_or_else(|| invalid("DOC paragraph text requires a text value", "text"))?;
    }
    Ok(text)
}

fn paragraph_position(node: &Node<'_>) -> Result<usize> {
    node.paragraph_position().map(Position::get).ok_or_else(|| {
        Error::new(
            Code::UnsupportedType,
            "DOC structural edits target ordinary main-story paragraphs",
        )
        .with_format(FileFormat::Doc)
    })
}

fn run_offset(
    doc: &Doc,
    view: Position,
    native: &litchi_doc::Paragraph,
    content: litchi_doc::CpRange,
    placement: Option<&Placement<'_>>,
) -> Result<u32> {
    let nav = Nav::new(doc);
    let misplaced = || {
        Error::new(
            Code::UnsupportedType,
            "place the run within its own body paragraph",
        )
        .with_format(FileFormat::Doc)
    };
    let at_index = |index: Position| -> Result<u32> {
        if index.get() == native.iter_runs().len() {
            return Ok(content.len());
        }
        native
            .iter_runs()
            .nth(index.get())
            .and_then(litchi_doc::Run::cp_range)
            .and_then(|r| r.start().checked_sub(content.start()))
            .ok_or_else(|| {
                Error::new(Code::OutOfRange, "DOC run position outside the paragraph")
                    .with_format(FileFormat::Doc)
            })
    };
    Ok(match placement {
        None | Some(Placement::End) => content.len(),
        Some(Placement::Start) => 0,
        Some(Placement::Position(index)) => at_index(*index)?,
        Some(Placement::Into(path, index)) => {
            if crate::path::resolve::get(&nav, path)?.paragraph_position() != Some(view) {
                return Err(misplaced());
            }
            index.map_or(Ok(content.len()), at_index)?
        },
        Some(Placement::Before(path) | Placement::After(path)) => {
            let (_, from, to) = crate::path::resolve::get(&nav, path)?
                .body_run()
                .filter(|(position, _, _)| *position == view)
                .ok_or_else(misplaced)?;
            if matches!(placement, Some(Placement::Before(_))) {
                from
            } else {
                to
            }
        },
    })
}

fn add_position(nav: &Nav<'_>, count: usize, placement: Option<&Placement<'_>>) -> Result<usize> {
    let position = match placement {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => {
            paragraph_position(&crate::path::resolve::get(nav, path)?)?
        },
        Some(Placement::After(path)) => {
            paragraph_position(&crate::path::resolve::get(nav, path)?)?.saturating_add(1)
        },
        Some(Placement::Into(path, position)) => {
            if crate::path::resolve::get(nav, path)?.element_kind() != super::spec::Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "DOC paragraphs can only be added within the body",
                )
                .with_format(FileFormat::Doc));
            }
            position.map_or(count, Position::get)
        },
    };
    if position > count {
        return Err(Error::new(
            Code::OutOfRange,
            "the DOC paragraph insertion position is outside the body",
        )
        .with_format(FileFormat::Doc));
    }
    Ok(position)
}

fn move_destination(
    nav: &Nav<'_>,
    from: usize,
    count: usize,
    placement: &Placement<'_>,
) -> Result<usize> {
    let last = count.checked_sub(1).ok_or_else(|| {
        Error::new(Code::PathNotFound, "the DOC body has no paragraphs")
            .with_format(FileFormat::Doc)
    })?;
    let anchor = |path: &PathArg<'_>| paragraph_position(&crate::path::resolve::get(nav, path)?);
    let destination = match placement {
        Placement::Start => 0,
        Placement::End => last,
        Placement::Position(position) => position.get(),
        Placement::Before(path) => {
            let anchor = anchor(path)?;
            if from < anchor { anchor - 1 } else { anchor }
        },
        Placement::After(path) => {
            let anchor = anchor(path)?;
            if from <= anchor { anchor } else { anchor + 1 }
        },
        Placement::Into(path, position) => {
            if crate::path::resolve::get(nav, path)?.element_kind() != super::spec::Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "DOC paragraphs can only be moved within the body",
                )
                .with_format(FileFormat::Doc));
            }
            position.map_or(last, Position::get)
        },
    };
    if destination >= count {
        return Err(Error::new(
            Code::OutOfRange,
            "the DOC paragraph move position is outside the body",
        )
        .with_format(FileFormat::Doc));
    }
    Ok(destination)
}

pub(super) fn paragraph_path(position: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("body"),
        Step::new("p").with(Predicate::Index(Position::new(position))),
    ])
}
