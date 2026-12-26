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

mod assignment;
pub(crate) mod decoration;
pub(crate) mod headers;
pub(super) mod lists;
mod mark;
pub(super) mod notes;
pub(crate) mod numbering;
mod run;
mod section_start;
pub(super) mod story;
pub(super) mod story_text;
mod style;
use run::{Format, fill};
pub(super) use run::{color, unsupported as unsupported_property};
use section_start::{run_of_breaks, section_breaks};

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{CharacterProperty, ParagraphValue, TextTarget};

use super::metadata::Change;
use super::{Doc, Nav, Node, StepPatch, WriteCommit};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::{IntoProps, PropValue, Props};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::{Scalar, ValueType};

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
            let istd = resolve_style(doc, &name, litchi_doc::parts::styles::StyleKind::Character)
                .map_err(|e| e.with_property_wire("rStyle"))?;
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
        props: &Props<'_>,
    ) -> Result<()> {
        match (style, self.layout.as_slice()) {
            (Some(istd), []) => edit.set_paragraph_style(position, istd),
            (Some(istd), values) => edit.set_paragraph_values_with_style(position, istd, values),
            (None, []) => return Ok(()),
            (None, values) => edit.set_paragraph_values(position, values),
        }
        .map_err(|err| decoration::layout_error(err, props))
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
                if run_of_breaks(doc, run)? {
                    continue;
                }
                for format in &self.formats {
                    if !format.matches_saved(reader, run)? {
                        return Err(refused());
                    }
                }
            }
        }
        if let Some(text) = &self.text {
            let saved = node.paragraph_text()?.ok_or_else(refused)?;
            let range = paragraph.content_cp_range().ok_or_else(refused)?;
            let lead = section_breaks(doc, range, &saved)? as usize;
            let text = litchi_doc::parts::text::display_text_breaks(text);
            if saved[lead..] != *text && saved != text {
                return Err(refused());
            }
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
        ParagraphValue::Background(Some(fill(name, value)?.into()))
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
            return decoration::parse(name, value).map_err(|err| err.with_property_wire(name));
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

fn conflict(first: &str, second: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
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

/// Assign the properties of one item in a group. In warning mode drop each
/// property the element refuses and assign the others, as the dispatcher does
/// for a command of its own.
pub(super) fn skipping(
    props: &Props<'_>,
    skip: Option<crate::batch::DocSkip>,
    adding: bool,
    assign: &mut dyn FnMut(&Props<'_>) -> Result<bool>,
) -> Result<(bool, Vec<Error>)> {
    let mut warnings = Vec::new();
    let mut rest = None;
    loop {
        let props = rest.as_ref().unwrap_or(props);
        if !warnings.is_empty() && props.is_empty() && !adding {
            return Ok((false, warnings));
        }
        let error = match assign(props) {
            Ok(changed) => return Ok((changed, warnings)),
            Err(error) => error,
        };
        let Some(next) = skip.and_then(|skip| skip(props, &error)) else {
            return Err(error);
        };
        warnings.push(error);
        rest = Some(next);
    }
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
        props.retain(&mut |key, _| !key.eq_ignore_ascii_case("font"));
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
        doc: &Doc,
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
        let mut assignment = Assignment::parse(props, replay).ok()?;
        assignment.resolve_styles(doc).ok()?;
        let formats = assignment.formats;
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
            } else if matches!(self.formats.first(), Some(Format::Style(_)))
                || !target.holds(format, replay)
            {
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
    let target = Target::of(node, true)?;
    if !matches!(target, Target::Paragraph { .. })
        || !replay && target.has_mixed_format(node.doc.reader()?, std::slice::from_ref(&format))
    {
        return Ok(None);
    }
    let holds = target.holds(&format, replay);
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
                    if runs.is_empty() && run_of_breaks(node.doc, &run)? {
                        continue;
                    }
                    let font = font_name(node.doc, &run)?;
                    runs.push((run, font));
                }
            }
            return Ok(Self::Paragraph { position, runs });
        }
        if let (Some((paragraph, start, end)), Some(run)) = (node.body_run(), node.run()) {
            if run_of_breaks(node.doc, run)? {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "this DOC run holds only the break of the section before it",
                )
                .with_format(FileFormat::Doc)
                .with_suggestion("select the paragraph or its next run"));
            }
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
        let lead = section_breaks(doc, expected, run.text()?)?;
        let mut cursor = u32::try_from(i64::from(expected.start() + lead) + *shift)
            .map_err(|_| effect_target_error())?;
        let len = replacement.unwrap_or(expected.len() - lead);
        let end = cursor.checked_add(len).ok_or_else(effect_target_error)?;
        *shift += i64::from(len) - i64::from(expected.len() - lead);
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
        let props = Props::from_props(props)?;
        let result = (|| -> Result<WriteCommit> {
            if let Some(commit) = self.set_document(&target, &props, limits)? {
                return Ok(commit);
            }
            if let Some(commit) = self.set_equation(&target, &props, limits)? {
                return Ok(commit);
            }
            if let Some(list) = self.list_target(&target)? {
                return Ok(self.write_list(list, &props, limits)?.0);
            }
            if let Some(index) = self.style_target(&target)? {
                return self.write_style(index, &props, limits);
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
            let (mut assignment, mark) = mark::Mark::parse(self, &props, replay)?;
            if assignment.len() + mark.len() == 0 {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a DOC write needs at least one property",
                )
                .with_format(FileFormat::Doc));
            }
            if !assignment.styles.is_empty()
                && target
                    .path()
                    .and_then(|p| p.path().last())
                    .is_some_and(|step| {
                        step.name().eq_ignore_ascii_case("r")
                            || step.name().eq_ignore_ascii_case("run")
                    })
            {
                assignment.run_style_alias(self, &props, false)?;
            }
            let character_style = assignment.run_style.is_some();
            let paragraph_style = assignment.resolve_text_styles(self, &props)?;
            let numbering = matches!(assignment.layout.first(), Some(ParagraphValue::List { .. }));
            let mut targets = resolve_targets(
                self,
                &target,
                limits.max_expanded_targets(),
                !assignment.formats.is_empty() && (paragraph_style.is_none() || character_style),
            )
            .map_err(|e| {
                if numbering
                    && e.code() == Code::UnsupportedCapability
                    && let Some(key) = lists::key(&props)
                {
                    return run::unsupported(
                        key,
                        "DOC list assignments require ordinary body paragraphs",
                    );
                }
                e
            })?;
            if numbering {
                if matches!(targets.first(), Some(Target::Run { .. })) {
                    return Err(run::unsupported(
                        lists::key(&props).unwrap_or("listStyle"),
                        "DOC list assignments require ordinary body paragraphs",
                    ));
                }
                // Continuation sees the preceding assignment of this selection.
                targets.reverse();
            }
            if matches!(targets.first(), Some(Target::Paragraph { .. })) {
                decoration::check_keys(&props)?;
                if character_style
                    && assignment.text.as_deref().map_or_else(
                        || targets.iter().any(|target| matches!(target, Target::Paragraph{runs,..} if runs.is_empty())),
                        str::is_empty,
                    )
                {
                    return Err(run::refused(
                        &props,
                        "rStyle",
                        "a paragraph character style requires text",
                    ));
                }
                assignment.paragraph_overrides();
            }
            mark.check_targets(&targets)?;
            let run_key = assignment.formats.iter().find_map(Format::run_only_key);
            if let Some(key) = run_key {
                if matches!(targets.first(), Some(Target::Paragraph { .. }))
                    && let Some(key) = assignment
                        .formats
                        .iter()
                        .filter_map(Format::run_only_key)
                        .find(|&name| {
                            !super::spec::PARAGRAPH_PROPS
                                .iter()
                                .any(|p| p.name == name && p.access.set)
                        })
                {
                    return Err(run::refused(
                        &props,
                        key,
                        &format!("DOC `{key}` requires a run target"),
                    ));
                }
                if assignment.text.is_some() {
                    return Err(run::refused(
                        &props,
                        key,
                        &format!("set DOC `text` and `{key}` separately"),
                    ));
                }
            }
            let reader = self.reader()?;
            let per_run = run_key.is_some()
                || character_style
                    && assignment.text.is_none()
                    && matches!(targets.first(), Some(Target::Paragraph { .. }))
                || (!replay
                    && assignment.text.is_none()
                    && targets
                        .iter()
                        .any(|t| t.has_mixed_format(reader, &assignment.formats)));
            // Identical direct sprmCKul bytes can be masked by a later
            // sprmCIstd or reset. Check effective formatting even on a no-op.
            let underline = assignment
                .formats
                .iter()
                .find(|f| matches!(f, Format::Underline(_)))
                .map(std::slice::from_ref);
            let run_style = assignment
                .formats
                .first()
                .filter(|f| matches!(f, Format::Style(_)) && assignment.formats.len() > 1);
            let mixed_style = paragraph_style.filter(|_| !assignment.formats.is_empty());
            // Keep the original view positions even when the editor omits
            // section marks from its paragraph numbering.
            let mut view_positions = Vec::new();
            if !assignment.layout.is_empty()
                || mark.len() != 0
                || character_style && matches!(targets.first(), Some(Target::Paragraph { .. }))
                || mixed_style.is_some()
                || per_run && matches!(targets.first(), Some(Target::Paragraph { .. }))
            {
                // CR-terminated edit slots exclude section marks. Resolve once,
                // including for styles and text in the same assignment.
                for target in &mut targets {
                    let Target::Paragraph { position, .. } = target else {
                        if let Some((key, _)) =
                            props.iter().find(|(k, _)| mark::paragraph_key(k.as_str()))
                        {
                            return Err(run::unsupported(
                                key.as_str(),
                                "a DOC run does not have this paragraph property",
                            ));
                        }
                        return Err(Error::new(
                            Code::UnsupportedCapability,
                            "DOC paragraph layout requires an ordinary main-story paragraph",
                        )
                        .with_format(FileFormat::Doc));
                    };
                    if mixed_style.is_some() || underline.is_some() || per_run || mark.len() != 0 {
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
                targets.len().saturating_mul(assignment.len() + mark.len()),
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
                        assignment.stage_paragraph(&mut preview, *position, Some(style), &props)?;
                        // Keep the original character style in the preview. A
                        // switch must be staged against the actual run below.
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
            for (index, target) in targets.iter().enumerate() {
                if character_style
                    && let Some(text) = &assignment.text
                    && let Target::Paragraph { position, runs } = target
                    && runs.is_empty()
                {
                    assignment.stage_paragraph(&mut edit, *position, paragraph_style, &props)?;
                    edit.replace_displayed_paragraph(*position, text)?;
                    assignment.format_initial_text(&mut edit, *position, &props)?;
                    operations += assignment.len();
                    continue;
                }
                if per_run && let Target::Paragraph { position, runs } = target {
                    assignment.stage_paragraph(&mut edit, *position, paragraph_style, &props)?;
                    operations += assignment.layout.len() + usize::from(paragraph_style.is_some());
                    let view = view_positions.get(index).copied().unwrap_or(*position);
                    let view = Node::paragraph(self, view);
                    operations +=
                        assignment.format_runs(&view, &mut edit, *position, runs, &props)?;
                    continue;
                }
                // A matching value might be inherited from the outgoing style.
                let switching_style = run_style.is_some_and(|style| !target.holds(style, replay));
                let leaf = if per_run {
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
                    let saved = match (format, target) {
                        (
                            Format::Character(_)
                            | Format::HighAnsi(_)
                            | Format::Ascii(_)
                            | Format::ScriptFont(..),
                            Target::Run { run, .. },
                        ) if !switching_style => format.matches_saved(self.reader()?, run)?,
                        _ => target.holds(format, replay),
                    };
                    if !switching_style
                        && saved
                        && !(mixed_style.is_some() && matches!(format, Format::Style(_)))
                    {
                        continue;
                    }
                    if let Target::Run { run, .. } = target {
                        assignment.stage_run(format, &mut edit, leaf, run, &props, replay)?;
                    } else {
                        format.stage(&mut edit, leaf, replay)?;
                    }
                    operations += 1;
                }
                if let Target::Paragraph { position, .. } = target {
                    assignment.stage_paragraph(&mut edit, *position, paragraph_style, &props)?;
                    operations += assignment.layout.len() + usize::from(paragraph_style.is_some());
                }
                if let Some(text) = &assignment.text {
                    match target {
                        Target::Paragraph { position, .. } => {
                            let slot = if assignment.layout.is_empty()
                                && mixed_style.is_none()
                                && mark.len() == 0
                                && !character_style
                            {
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
            if mark.len() != 0 {
                mark.stage_targets(
                    self,
                    &mut edit,
                    &targets,
                    &view_positions,
                    assignment.text.is_some(),
                )?;
                operations += mark.len() * targets.len();
            }
            let candidate = self.publish(edit, operations, limits)?;
            if per_run || run_style.is_some() || mixed_style.is_some() || underline.is_some() {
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
                            let formats = if per_run || run_style.is_some() {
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
        result.map_err(|e| run::target_error(&props, e))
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
            if let Some(added) = self.add_list(&parent, &node, limits)? {
                return Ok(added);
            }
            if parent.element_kind() == super::spec::Kind::Styles
                && node.kind_name().eq_ignore_ascii_case("style")
            {
                return self.add_style(&node, limits);
            }
            if let Some(added) = self.add_header(&parent, &node, limits)? {
                return Ok(added);
            }
            if let Some(added) = self.add_note(&parent, &node, limits)? {
                return Ok(added);
            }
            if let Some(added) = self.add_story_text(&parent, &node, limits)? {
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
            let fills = position == count && self.fills_section(text)?;
            if fills {
                edit.remove_paragraph(Position::new(count - 1))?;
            }
            let position = position - usize::from(fills);
            Ok((self.publish(edit, 1, limits)?, paragraph_path(position)))
        })();
        self.check_source()?;
        result.map_err(|e| run::target_error(node.props(), e))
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
            if key.eq_ignore_ascii_case("specVanish") {
                boolean(value, "specVanish")?;
                return Err(run::unsupported(
                    key.as_str(),
                    "a DOC style separator requires a line break",
                ));
            }
            if !super::spec::RUN_PROPS
                .iter()
                .any(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            {
                return Err(Error::new(
                    if mark::paragraph_key(key.as_str()) {
                        Code::UnsupportedProperty
                    } else {
                        Code::UnsupportedCapability
                    },
                    "unsupported DOC run addition property",
                )
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Doc));
            }
            staged = staged.saturating_add(value.as_text().map_or(0, str::len));
        }
        limit(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        let mut assignment = Assignment::parse(node.props(), false)?;
        assignment.run_style_alias(self, node.props(), true)?;
        assignment.default_underline();
        // A character style precedes direct overrides in the CHPX.
        if let Some(name) = assignment.run_style.take() {
            let istd = resolve_style(self, &name, litchi_doc::parts::styles::StyleKind::Character)
                .map_err(|e| {
                    story_text::named(
                        e,
                        story_text::key_of(node.props(), |k| {
                            k.eq_ignore_ascii_case("rStyle") || k.eq_ignore_ascii_case("style")
                        }),
                    )
                })?;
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
            format
                .stage(&mut edit, span, false)
                .map_err(|e| format.named_error(e, node.props()))?;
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
            if !mark::named(key.as_str())
                && !super::spec::PARAGRAPH_PROPS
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
        decoration::check_keys(props)?;
        let (mut assignment, mark) = mark::Mark::parse(self, props, false)?;
        if let Some(ParagraphValue::List { adding, .. }) = assignment.layout.first_mut() {
            *adding = true;
        }
        assignment.default_underline();
        assignment.paragraph_overrides();
        let character_style = assignment.run_style.is_some();
        let style = assignment.resolve_text_styles(self, props)?;
        let text = assignment.text.as_deref().unwrap_or_default();
        if text.is_empty() && character_style {
            return Err(run::refused(
                props,
                "rStyle",
                "a paragraph character style requires text",
            ));
        }
        if text.is_empty() && !assignment.formats.is_empty() {
            return Err(invalid(
                "character formatting on an added DOC paragraph requires non-empty text",
                "text",
            ));
        }
        let operations = assignment.len() + mark.len() + usize::from(assignment.text.is_none());
        limit(LimitKind::Operations, operations, limits.max_operations())?;
        limit(
            LimitKind::StagedBytes,
            text.len(),
            limits.max_staged_bytes(),
        )?;
        let mut edit = self.native_edit(limits)?;
        let fills = position == count && self.fills_section(text)?;
        let view = Position::new(position - usize::from(fills));
        // A standalone section mark occupies a view position but no edit slot.
        let slot = if position == count && position > 0 {
            Position::new(self.edit_position(Position::new(position - 1))?.get() + 1)
        } else {
            self.edit_position(view)?
        };
        edit.insert_paragraph(slot, text)?;
        let slot = Position::new(slot.get() - usize::from(fills));
        if fills {
            edit.remove_paragraph(slot)?;
        }
        assignment.stage_paragraph(&mut edit, slot, style, props)?;
        assignment.format_initial_text(&mut edit, slot, props)?;
        mark.stage(&mut edit, slot, None)?;
        let candidate = self.publish(edit, operations, limits)?;
        assignment.verify_paragraph(&candidate.after, view, style)?;
        Ok((candidate, paragraph_path(view.get())))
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
            if let Some(index) = self.style_target(&target)? {
                limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
                limit(LimitKind::Operations, 1, limits.max_operations())?;
                let mut edit = self.native_edit(limits)?;
                edit.remove_style(index).map_err(|e| {
                    let reason = e.to_string();
                    let error = Error::from(e);
                    if error.code() == Code::DocumentProtected {
                        return error;
                    }
                    Error::new(Code::UnsupportedCapability, reason).with_format(FileFormat::Doc)
                })?;
                return self.publish(edit, 1, limits);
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

    /// Move one ordinary paragraph or section break.
    pub(crate) fn move_to_with_limits<'p, 'q>(
        &self,
        path: PathArg<'p>,
        placement: Placement<'q>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source()?;
        let result = (|| {
            let nav = Nav::new(self);
            let node = crate::path::resolve::get(&nav, &path)?;
            if node.element_kind() == super::spec::Kind::Section {
                return super::marks_write::section::move_break(&node, &nav, &placement, limits);
            }
            let from = paragraph_position(&node)?;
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
                edit.swap_paragraphs(Position::new(first), Position::new(second))?;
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

pub(super) fn add_position(
    nav: &Nav<'_>,
    count: usize,
    placement: Option<&Placement<'_>>,
) -> Result<usize> {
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
