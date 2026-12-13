//! Unified DOC writes over the primary native body transaction
//! (`litchi_doc::Package::edit`).
//!
//! Targets resolve against the caller's immutable handle. One call stages
//! every selected operation into one native edit and publishes one commit:
//!
//! - `set` on `/body/p[N]`: `text`, and run formatting (`bold`, `italic`,
//!   `underline`, `size`, `color`, `font`) over the whole paragraph;
//! - `set` on `/body/p[N]/r[M]`: the same keys on one run;
//! - `add` of a paragraph under `/body`, `remove` of paragraphs or runs,
//!   `move_to` and `swap` of paragraphs.
//!
//! A formatting key whose value every selected run already reads as is not
//! staged, so an assignment that changes nothing publishes the source handle
//! unchanged. Signed handles refuse before staging, and the native editor
//! refuses encrypted sources.

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{CharacterProperty, CharacterValue, TextTarget};
use litchi_doc::formatting::{Assignment as NativeFormatting, RunValue};
use litchi_doc::formatting::{FormatChecks, RunFormatting};
use litchi_doc::parts::chp::{HighlightColor, UnderlineStyle};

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
    Bold(bool),
    Italic(bool),
    Size(u16),
    Color(Option<[u8; 3]>),
    Font(String),
    /// A character style, by stylesheet index.
    Style(u16),
}

impl Format {
    /// Whether `run` already reads as this value.
    fn holds(&self, run: &RunFormatting, font: Option<&str>) -> bool {
        let (check, matches) = match self {
            Self::Bold(value) => return run.has_toggle_value(FormatChecks::BOLD, *value),
            Self::Italic(value) => return run.has_toggle_value(FormatChecks::ITALIC, *value),
            Self::Size(value) => (
                FormatChecks::SIZE,
                run.properties().font_size == Some(*value),
            ),
            Self::Color(value) => (
                FormatChecks::COLOR,
                run.properties()
                    .color
                    .map(|(red, green, blue)| [red, green, blue])
                    == *value,
            ),
            Self::Font(value) => (FormatChecks::FONT, font == Some(value.as_str())),
            Self::Style(istd) => (
                FormatChecks::STYLE,
                run.properties()
                    .style_index
                    .unwrap_or(super::parts::DEFAULT_CHARACTER_STYLE)
                    == *istd,
            ),
        };
        matches && !run.ordered_format_checks().contains(check)
    }

    fn stage(&self, edit: &mut litchi_doc::Edit<'static>, target: TextTarget) -> Result<()> {
        match self {
            Self::Bold(value) => {
                edit.set_character_property(target, CharacterProperty::Bold, *value)
            },
            Self::Italic(value) => {
                edit.set_character_property(target, CharacterProperty::Italic, *value)
            },
            Self::Size(value) => edit.set_character_value(target, CharacterValue::Size(*value)),
            Self::Color(value) => edit.set_character_value(target, CharacterValue::Color(*value)),
            Self::Font(value) => edit.set_character_value(target, CharacterValue::Font(value)),
            Self::Style(istd) => edit.set_character_value(target, CharacterValue::Style(*istd)),
        }
        .map_err(Error::from)
    }
}

/// The parsed properties of one `set` call.
#[derive(Debug, Default)]
struct Assignment {
    text: Option<String>,
    formats: Vec<Format>,
    run_values: Vec<RunValue>,
    outline_level: Option<u8>,
    /// `style`, `styleId` or `styleName`: a paragraph style, by id or name.
    style: Option<String>,
    /// `rStyle`: a character style, by id or name.
    run_style: Option<String>,
}

impl Assignment {
    fn parse(props: &Props<'_>) -> Result<Self> {
        let mut assignment = Self::default();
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
            } else if let Some(run_value) = run_formatting(name, value)? {
                // Synonyms such as hidden and vanish address one native flag.
                // Contradictory assignments must fail before any write.
                if let Some(previous) = assignment
                    .run_values
                    .iter()
                    .find(|v| std::mem::discriminant(*v) == std::mem::discriminant(&run_value))
                {
                    if *previous != run_value {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "conflicting assignments to one DOC run property",
                        )
                        .with_format(FileFormat::Doc)
                        .with_property_wire(name.to_owned()));
                    }
                } else {
                    assignment.run_values.push(run_value);
                }
            } else if name.eq_ignore_ascii_case("outlineLvl") {
                let level = super::marks_write::int(value, "outlineLvl")?;
                assignment.outline_level = Some(
                    u8::try_from(level)
                        .ok()
                        .filter(|n| *n <= 9)
                        .ok_or_else(|| {
                            invalid("DOC outline level must be 0 through 9", "outlineLvl")
                        })?,
                );
            } else if name.eq_ignore_ascii_case("size") {
                assignment.formats.push(Format::Size(size(value)?));
            } else if name.eq_ignore_ascii_case("color") {
                assignment.formats.push(Format::Color(color(value)?));
            } else if ["style", "styleId", "styleName"]
                .iter()
                .any(|key| name.eq_ignore_ascii_case(key))
            {
                assignment.style = Some(style_value(value, "style")?);
            } else if name.eq_ignore_ascii_case("rStyle") {
                assignment.run_style = Some(style_value(value, "rStyle")?);
            } else if name.eq_ignore_ascii_case("font") {
                let font = value
                    .as_text()
                    .filter(|font| !font.is_empty())
                    .ok_or_else(|| invalid("DOC font requires a non-empty font name", "font"))?;
                assignment.formats.push(Format::Font(font.to_owned()));
            } else {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the requested DOC property is not writable",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            }
        }
        Ok(assignment)
    }

    fn len(&self) -> usize {
        self.formats.len()
            + self.run_values.len()
            + usize::from(self.outline_level.is_some())
            + if self.text.is_some() { 1 } else { 0 }
            + if self.style.is_some() { 1 } else { 0 }
            + if self.run_style.is_some() { 1 } else { 0 }
    }

    /// Resolve the style names against the document: a paragraph style
    /// becomes its index, a character style a [`Format::Style`].
    fn resolve_styles(&mut self, doc: &Doc) -> Result<Option<u16>> {
        if let Some(name) = self.run_style.take() {
            let istd = resolve_style(doc, &name, litchi_doc::parts::styles::StyleKind::Character)?;
            self.formats.push(Format::Style(istd));
        }
        self.style
            .as_deref()
            .map(|name| resolve_style(doc, name, litchi_doc::parts::styles::StyleKind::Paragraph))
            .transpose()
    }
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

pub(super) fn invalid(message: &'static str, key: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_property_wire(key)
        .with_format(FileFormat::Doc)
}

/// A direct paragraph `bold` or `italic` assignment a coalesced body run
/// stages: the leaf property, the requested value, and
/// whether every run of the resolved paragraph already reads as it (the
/// isolated setter's no-op test).
pub(super) fn paragraph_toggle(
    node: &Node<'_>,
    key: &str,
    value: &PropValue<'_>,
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
    let target = Target::of(node, true)?;
    // Coalesced Boolean edits can undo literal values only.
    if target.byte_patch_toggle(&format).is_some() {
        return Ok(None);
    }
    let holds = target.holds(&format);
    Ok(Some((property, enabled, holds)))
}

fn boolean(value: &PropValue<'_>, key: &'static str) -> Result<bool> {
    value
        .with_coerced(ValueType::Bool, |value| match value {
            Some(Scalar::Bool(value)) => Ok(value),
            _ => Err(invalid("DOC character formatting requires a boolean", key)),
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Doc))
}

fn run_formatting(key: &str, value: &PropValue<'_>) -> Result<Option<RunValue>> {
    use super::marks_write::token;
    let v = if key.eq_ignore_ascii_case("underline") {
        let style = token(
            value,
            ValueType::Token(&super::spec::UNDERLINE),
            "underline",
        )?;
        use UnderlineStyle as U;
        let choices = [
            U::None,
            U::Single,
            U::Double,
            U::Dotted,
            U::Dashed,
            U::Wavy,
            U::Thick,
            U::WordsOnly,
            U::DashDot,
            U::DashDotDot,
        ];
        RunValue::Underline(
            choices
                .into_iter()
                .find(|s| super::spec::underline_name(*s) == style)
                .ok_or_else(|| invalid("unknown DOC underline style", "underline"))?,
        )
    } else if key.eq_ignore_ascii_case("highlight") {
        let color = token(
            value,
            ValueType::Token(&super::spec::HIGHLIGHT),
            "highlight",
        )?;
        use HighlightColor as H;
        let choices = [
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
        ];
        RunValue::Highlight(
            choices
                .into_iter()
                .find(|c| super::parts::highlight(*c) == color)
                .ok_or_else(|| invalid("unknown DOC highlight colour", "highlight"))?,
        )
    } else if key.eq_ignore_ascii_case("charSpacing") {
        let twips = value
            .with_coerced(ValueType::Length(super::spec::SIGNED_POINTS), |scalar| {
                let Some(Scalar::Length(length)) = scalar else {
                    return Err(invalid(
                        "DOC character spacing requires a length",
                        "charSpacing",
                    ));
                };
                let emu = length.emu();
                if emu % 635 != 0 {
                    return Err(invalid(
                        "DOC character spacing requires whole twips",
                        "charSpacing",
                    ));
                }
                i16::try_from(emu / 635)
                    .ok()
                    .filter(|n| (-31680..=31680).contains(n))
                    .ok_or_else(|| {
                        invalid(
                            "DOC character spacing exceeds the signed twip range",
                            "charSpacing",
                        )
                    })
            })
            .map_err(|e| {
                e.with_property_wire("charSpacing")
                    .with_format(FileFormat::Doc)
            })?;
        RunValue::Spacing(twips)
    } else if key.eq_ignore_ascii_case("vanish") || key.eq_ignore_ascii_case("hidden") {
        RunValue::Hidden(boolean(value, "hidden")?)
    } else if key.eq_ignore_ascii_case("dstrike") {
        RunValue::DoubleStrike(boolean(value, "dstrike")?)
    } else if let Some(name) = ["lang.latin", "lang.ea", "lang.cs"]
        .into_iter()
        .find(|n| key.eq_ignore_ascii_case(n))
    {
        let id = value
            .as_text()
            .and_then(|tag| {
                litchi_doc::formatting::language_id(tag).or_else(|| {
                    let hex = tag.strip_prefix("0x")?;
                    (hex.len() == 4 && hex.bytes().all(|b| b.is_ascii_hexdigit()))
                        .then(|| u16::from_str_radix(hex, 16).ok())
                        .flatten()
                })
            })
            .ok_or_else(|| invalid("the language needs an exact Windows locale name", name))?;
        match name {
            "lang.latin" => RunValue::LatinLanguage(id),
            "lang.ea" => RunValue::EastAsianLanguage(id),
            _ => RunValue::ComplexScriptLanguage(id),
        }
    } else {
        return Ok(None);
    };
    Ok(Some(v))
}

fn run_check(value: RunValue) -> FormatChecks {
    match value {
        RunValue::Underline(_) => FormatChecks::UNDERLINE,
        RunValue::Spacing(_) => FormatChecks::SPACING,
        RunValue::Highlight(_) => FormatChecks::HIGHLIGHT,
        RunValue::LatinLanguage(_) => FormatChecks::LATIN_LANGUAGE,
        RunValue::EastAsianLanguage(_) => FormatChecks::EAST_ASIAN_LANGUAGE,
        RunValue::ComplexScriptLanguage(_) => FormatChecks::COMPLEX_SCRIPT_LANGUAGE,
        RunValue::Hidden(_) => FormatChecks::HIDDEN,
        RunValue::DoubleStrike(_) => FormatChecks::DOUBLE_STRIKE,
    }
}

fn holds_run_value(run: &RunFormatting, value: RunValue) -> bool {
    let p = run.properties();
    let (check, matches) = match value {
        RunValue::Underline(v) => (FormatChecks::UNDERLINE, run.has_underline_style(v)),
        RunValue::Highlight(v) => (
            FormatChecks::HIGHLIGHT,
            p.highlight.unwrap_or(HighlightColor::None) == v,
        ),
        RunValue::Spacing(v) => (FormatChecks::SPACING, p.char_spacing.unwrap_or(0) == v),
        RunValue::LatinLanguage(id) => (FormatChecks::LATIN_LANGUAGE, p.language_id == Some(id)),
        RunValue::EastAsianLanguage(id) => (
            FormatChecks::EAST_ASIAN_LANGUAGE,
            p.language_id_fe == Some(id),
        ),
        RunValue::ComplexScriptLanguage(id) => (
            FormatChecks::COMPLEX_SCRIPT_LANGUAGE,
            p.language_id_bidi == Some(id) && !run.has_legacy_complex_script_language(),
        ),
        RunValue::Hidden(v) => return run.has_toggle_value(FormatChecks::HIDDEN, v),
        RunValue::DoubleStrike(v) => return run.has_toggle_value(FormatChecks::DOUBLE_STRIKE, v),
    };
    matches && !run.ordered_format_checks().contains(check)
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
        runs: Vec<(RunFormatting, Option<String>)>,
    },
    Run {
        paragraph: Position,
        start: u32,
        end: u32,
        ordinal: Position,
        run: Box<litchi_doc::Run>,
        spans: Vec<(RunFormatting, Option<String>)>,
    },
}

impl Target {
    fn of(node: &Node<'_>, read_runs: bool) -> Result<Self> {
        let check_field = |range: Option<litchi_doc::CpRange>| -> Result<()> {
            if read_runs
                && range.is_some_and(|r| node.doc.0.reader.main_field_controls_character_format(r))
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    litchi_doc::body_text::Refusal::FieldResultFormatting.to_string(),
                )
                .with_format(FileFormat::Doc));
            }
            Ok(())
        };
        if let Some(position) = node.paragraph_position() {
            let mut runs = Vec::new();
            if read_runs && let Some(paragraph) = node.native_paragraph()? {
                check_field(paragraph.cp_range())?;
                for run in paragraph.runs()? {
                    runs.extend(formatting_spans(node.doc, &run)?);
                }
            }
            return Ok(Self::Paragraph { position, runs });
        }
        if let (Some((paragraph, start, end)), Some(run)) = (node.body_run(), node.run()) {
            check_field(run.cp_range())?;
            return Ok(Self::Run {
                paragraph,
                start,
                end,
                ordinal: node.own_position().ok_or_else(scope_error)?,
                spans: if read_runs {
                    formatting_spans(node.doc, run)?
                } else {
                    Vec::new()
                },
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

    fn leaf(&self, doc: &Doc) -> Result<TextTarget> {
        Ok(match self {
            Self::Paragraph { position, .. } => {
                TextTarget::body_paragraph(doc.edit_position(*position)?)
            },
            Self::Run {
                paragraph,
                start,
                end,
                ..
            } => TextTarget::BodySpan {
                paragraph: doc.edit_position(*paragraph)?,
                start: *start,
                end: *end,
            },
        })
    }

    fn byte_patch_toggle(&self, format: &Format) -> Option<(CharacterProperty, bool)> {
        let (flag, property, value) = match format {
            Format::Bold(v) => (FormatChecks::BOLD, CharacterProperty::Bold, *v),
            Format::Italic(v) => (FormatChecks::ITALIC, CharacterProperty::Italic, *v),
            _ => return None,
        };
        // The Boolean patch compares only the previous literal. The native
        // byte-patch path also verifies the rest of the modifier sequence.
        let needs_patch = |run: &RunFormatting| {
            (run.relative_toggles() | run.ordered_format_checks()).contains(flag)
        };
        let required = match self {
            Self::Paragraph { runs, .. } => {
                !uniform_source(runs, flag) || runs.iter().any(|(r, _)| needs_patch(r))
            },
            Self::Run { spans, run, .. } => {
                run.text().is_ok_and(|t| t.starts_with('\x0c'))
                    || spans.len() > 1
                    || spans.iter().any(|(r, _)| needs_patch(r))
            },
        };
        required.then_some((property, value))
    }

    fn spans(&self) -> &[(RunFormatting, Option<String>)] {
        match self {
            Self::Paragraph { runs, .. } => runs,
            Self::Run { spans, .. } => spans,
        }
    }

    fn holds(&self, format: &Format) -> bool {
        holds_format(self.spans(), format)
    }
}

// Check the private candidate before it can leave the atomic step. Equal
// inline properties can merge spans whose effective formatting differs.
fn check_boundaries(after: &Doc, targets: &[Target], assignment: &Assignment) -> Result<()> {
    for target in targets {
        let Target::Run {
            paragraph,
            ordinal,
            start,
            end,
            ..
        } = target
        else {
            continue;
        };
        let p = after
            .reader()?
            .body_paragraph(*paragraph)?
            .ok_or_else(scope_error)?;
        let selected = p.iter_runs().nth(ordinal.get()).ok_or_else(scope_error)?;
        let range = selected.cp_range().ok_or_else(scope_error)?;
        let origin = p.content_cp_range().ok_or_else(scope_error)?.start();
        if range.start() == origin.saturating_add(*start)
            && range.end() == origin.saturating_add(*end)
            && assignment.text.is_none()
        {
            continue;
        }
        let spans = formatting_spans(after, selected)?;
        if assignment
            .text
            .as_ref()
            .is_some_and(|text| selected.text().ok() != Some(text.as_str()))
            || !assignment.formats.iter().all(|f| holds_format(&spans, f))
            || !assignment
                .run_values
                .iter()
                .all(|v| holds_value(&spans, *v))
        {
            return Err(scope_error());
        }
    }
    Ok(())
}

fn scope_error() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "the DOC formatting edit would change the addressed run and affect neighboring text on repetition",
    ).with_format(FileFormat::Doc)
}

fn uniform_source(spans: &[(RunFormatting, Option<String>)], key: FormatChecks) -> bool {
    let Some((first, _)) = spans.first() else {
        return false;
    };
    let literal = first.has_literal(key);
    spans
        .iter()
        .all(|(span, _)| span.has_literal(key) == literal)
}

fn holds_format(spans: &[(RunFormatting, Option<String>)], format: &Format) -> bool {
    let property = match format {
        Format::Bold(_) => FormatChecks::BOLD,
        Format::Italic(_) => FormatChecks::ITALIC,
        Format::Size(_) => FormatChecks::SIZE,
        Format::Color(_) => FormatChecks::COLOR,
        Format::Font(_) => FormatChecks::FONT,
        Format::Style(_) => FormatChecks::STYLE,
    };
    uniform_source(spans, property)
        && spans
            .iter()
            .all(|(run, font)| format.holds(run, font.as_deref()))
}

fn holds_value(spans: &[(RunFormatting, Option<String>)], value: RunValue) -> bool {
    uniform_source(spans, run_check(value))
        && spans.iter().all(|(span, _)| holds_run_value(span, value))
}

fn formatting_spans(
    doc: &Doc,
    run: &litchi_doc::Run,
) -> Result<Vec<(RunFormatting, Option<String>)>> {
    let reader = doc.reader()?;
    reader
        .formatting_spans(run)?
        .into_iter()
        .map(|span| {
            let font = match span.properties().font_index {
                Some(ftc) => reader.font_name(ftc)?.map(str::to_owned),
                None => None,
            };
            Ok((span, font))
        })
        .collect()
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

pub(super) fn limit(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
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
        self.formatted_edit(limits, &[])
    }

    pub(super) fn formatted_edit(
        &self,
        limits: &SemanticLimits,
        changes: &[NativeFormatting],
    ) -> Result<litchi_doc::Edit<'static>> {
        self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
        let source_bytes = self
            .retained_source_len()
            .map_or(0, |bytes| usize::try_from(bytes).unwrap_or(usize::MAX));
        let options = super::edit_options(super::body_transaction_limits_with_source(
            *limits,
            source_bytes,
            limits.max_snapshot_bytes(),
        ));
        Ok(self.edit_source()?.edit_with_formatting(options, changes)?)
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

    /// Apply `props` to the selected paragraphs or runs in one native edit.
    pub(crate) fn set_with_limits<'p, 'v>(
        &self,
        target: TargetArg<'p>,
        props: impl IntoProps<'v>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let result = (|| -> Result<WriteCommit> {
            let props = Props::from_props(props)?;
            if crate::format::ole_metadata::is_target(&target) {
                return self.set_metadata(&props, limits);
            }
            if let Some(commit) = self.set_table_borders(&target, &props, limits)? {
                return Ok(commit);
            }
            if let Some(commit) = self.set_equation(&target, &props, limits)? {
                return Ok(commit);
            }
            if let Some(commit) = self.set_mark(&target, &props, limits)? {
                return Ok(commit);
            }
            let mut assignment = Assignment::parse(&props)?;
            if assignment.len() == 0 {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a DOC write needs at least one property",
                )
                .with_format(FileFormat::Doc));
            }
            let paragraph_style = assignment.resolve_styles(self)?;
            let targets = resolve_targets(
                self,
                &target,
                limits.max_expanded_targets(),
                !assignment.formats.is_empty() || !assignment.run_values.is_empty(),
            )?;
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
            let mut changes = Vec::new();
            for target in &targets {
                if let (Some(style), Target::Paragraph { position, .. }) = (paragraph_style, target)
                {
                    changes.push(NativeFormatting::ParagraphStyle(
                        self.edit_position(*position)?,
                        style,
                    ));
                }
                let mut changed_style = paragraph_style.is_some();
                for format in &assignment.formats {
                    if let Format::Style(style) = format
                        && (changed_style || !target.holds(format))
                    {
                        changes.push(NativeFormatting::CharacterStyle(target.leaf(self)?, *style));
                        changed_style = true;
                    }
                }
                if let Some(level) = assignment.outline_level {
                    let Target::Paragraph { position, .. } = target else {
                        return Err(invalid(
                            "DOC outline level applies to a paragraph",
                            "outlineLvl",
                        ));
                    };
                    changes.push(NativeFormatting::OutlineLevel(
                        self.edit_position(*position)?,
                        level,
                    ));
                }
                for format in &assignment.formats {
                    if matches!(format, Format::Color(None))
                        && (changed_style || !target.holds(format))
                    {
                        changes.push(NativeFormatting::AutomaticColor(target.leaf(self)?));
                    }
                    if let Some((property, enabled)) = target.byte_patch_toggle(format)
                        && (changed_style || !target.holds(format))
                    {
                        changes.push(NativeFormatting::Toggle(
                            target.leaf(self)?,
                            property,
                            enabled,
                        ));
                    }
                }
                for &value in &assignment.run_values {
                    if let RunValue::LatinLanguage(id) = value
                        && !changed_style
                        && target
                            .spans()
                            .iter()
                            .any(|(span, _)| span.masks_latin_language(id))
                    {
                        return Err(Error::new(Code::UnsupportedCapability,"the DOC character style would override the requested language in LibreOffice").with_property_wire("lang.latin").with_format(FileFormat::Doc));
                    }
                    let holds = holds_value(target.spans(), value);
                    if changed_style || !holds {
                        changes.push(NativeFormatting::Run(target.leaf(self)?, value));
                    }
                }
            }
            let mut edit = self.formatted_edit(limits, &changes)?;
            let mut operations = changes.len();
            for target in &targets {
                let style_changes_formatting = paragraph_style.is_some()
                    || assignment
                        .formats
                        .iter()
                        .any(|f| matches!(f, Format::Style(_)) && !target.holds(f));
                for format in &assignment.formats {
                    if matches!(format, Format::Style(_) | Format::Color(None))
                        || target.byte_patch_toggle(format).is_some()
                        || !style_changes_formatting && target.holds(format)
                    {
                        continue;
                    }
                    format.stage(&mut edit, target.leaf(self)?)?;
                    operations += 1;
                }
                if let Some(text) = &assignment.text {
                    match target {
                        Target::Paragraph { position, .. } => {
                            edit.replace_displayed_paragraph(self.edit_position(*position)?, text)?;
                            operations += 1;
                        },
                        Target::Run { run, .. } => {
                            if run.text()? != text {
                                edit.replace_text(target.leaf(self)?, text)?;
                                operations += 1;
                            }
                        },
                    }
                }
            }
            let candidate = self.publish(edit, operations, limits)?;
            if operations > 0
                && (!assignment.formats.is_empty() || !assignment.run_values.is_empty())
            {
                check_boundaries(&candidate.after, &targets, &assignment)?;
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

    /// Insert one ordinary paragraph under `/body`.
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
            if !kind.eq_ignore_ascii_case("p") && !kind.eq_ignore_ascii_case("paragraph") {
                return Err(Error::new(
                    Code::UnsupportedElement,
                    "DOC adds ordinary paragraphs only",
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

    /// Remove the selected paragraphs, or the text of the selected runs.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        target: TargetArg<'p>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source()?;
        let result = (|| {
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
                    Target::Run { .. } => edit.replace_text(target.leaf(self)?, "")?,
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

fn add_text<'a>(props: &'a Props<'_>) -> Result<&'a str> {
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

fn paragraph_path(position: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("body"),
        Step::new("p").with(Predicate::Index(Position::new(position))),
    ])
}
