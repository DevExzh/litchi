//! Rich text formatting on shapes, paragraphs, runs and table cells, staged
//! through the native `set_text_properties` edits of both PPTX owners.
pub(in crate::format::pptx) mod glyph;
mod paragraph;
pub(in crate::format::pptx) mod picture_fill;
use super::{Commit, Editable, Pptx, Proof, allocation, bound, error, validate_text};
use crate::format::pptx::Nav;
use crate::format::pptx::node::Item;
use crate::format::pptx::spec::{
    CELL_WRITE_TABLE, PARAGRAPH_WRITE_TABLE, RUN_WRITE_TABLE, TextSetter,
};
use crate::registry::{Operation, Table};
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Base, Color, ColorContext, Scalar};
use crate::{Code, Props, Result};
use litchi_core::Position;
use litchi_drawingml::geom::Preset;
use litchi_drawingml::geometry::{Formula, Guide, Limits as GeometryLimits, validate_adjustments};
use litchi_drawingml::text::{
    Alignment, Anchor, Autofit, Columns, Direction, Strike, TextPoint, Underline, Wrap,
};
use litchi_pptx::opened::{
    CellFill, CellMargin, CellStyle, Rgb, ShapeFill, TextAssignment, TextProperties, TextTarget,
};
use litchi_pptx::opened::{
    CharacterFormat, DrawingFormat, ParagraphFormat, ShapeStyle, TextFrameFormat,
};
pub(super) use paragraph::Tab;
use paragraph::{line_spacing, list_style, tab_stops};
use std::collections::HashSet;
use std::sync::Arc;

/// The text element a path or query addresses.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum TextKind {
    Paragraph,
    Run,
    Cell,
}

/// Whether the markup of a shape or table fills something with an image.
pub(super) fn holds_image(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"blipFill").is_some()
}

fn kind_of(name: &str) -> Option<TextKind> {
    if name.eq_ignore_ascii_case("paragraph") || name.eq_ignore_ascii_case("p") {
        Some(TextKind::Paragraph)
    } else if ["run", "r", "linebreak", "br"]
        .iter()
        .any(|alias| name.eq_ignore_ascii_case(alias))
    {
        Some(TextKind::Run)
    } else if name.eq_ignore_ascii_case("tc") || name.eq_ignore_ascii_case("cell") {
        Some(TextKind::Cell)
    } else {
        None
    }
}

/// Classify a mutation target by its last path step or its query subjects,
/// without resolving it.
pub(super) fn classify(target: &TargetArg<'_>) -> Option<TextKind> {
    if let Some(path) = target.path() {
        return path
            .path()
            .steps()
            .last()
            .and_then(|step| kind_of(step.name()));
    }
    let query = target.query()?.query()?;
    let mut kinds = query
        .alternatives()
        .iter()
        .map(|alternative| alternative.subject().element().name().and_then(kind_of));
    let first = kinds.next()??;
    kinds.all(|kind| kind == Some(first)).then_some(first)
}

/// Admitted rich text assignments, owned so they outlive the props borrow.
#[derive(Clone, Default)]
pub(in crate::format::pptx) struct TextValues {
    text: Option<String>,
    bold: Option<Option<bool>>,
    italic: Option<Option<bool>>,
    size: Option<Option<u32>>,
    color: Option<Option<Rgb>>,
    font: Option<Option<String>>,
    latin: Option<Option<String>>,
    east_asian: Option<Option<String>>,
    complex_script: Option<Option<String>>,
    language: Option<Option<String>>,
    character: CharacterFormat<'static>,
    paragraph: ParagraphFormat,
    paragraph_language: Option<Option<String>>,
    pub(super) include_paragraph_mark: bool,
    tabs: Option<Box<[Tab]>>,
    frame: TextFrameFormat,
    drawing: Option<Box<DrawingFormat>>,
    style: Option<Box<super::super::style::Assignments>>,
    glyph: Option<Box<glyph::Glyph>>,
    picture: Option<Box<picture_fill::Assignments>>,
    cell_style: Option<Box<CellStyle>>,
    align: Option<Option<Alignment>>,
    underline: Option<Option<Underline>>,
    strike: Option<Option<Strike>>,
    fill: Option<Option<CellFill>>,
    span: [Option<u16>; 2],
    borders: Vec<(
        litchi_pptx::table::CellEdge,
        Option<litchi_pptx::table::CellBorder>,
    )>,
    valign: Option<Option<Anchor>>,
    margins: [Option<Option<i64>>; 4],
    shape_fill: Option<Option<ShapeFill>>,
    geometry: Option<Preset>,
    adjustments: Option<Box<Adjustments>>,
}

#[derive(Clone, Default)]
struct Adjustments {
    bytes: usize,
    guides: Vec<Guide>,
}

pub(super) fn adjustment_charge(input: &str) -> usize {
    input
        .len()
        .saturating_add(input.split(',').count().saturating_mul(size_of::<Guide>()))
}

fn adjustments(input: &str) -> Result<Box<Adjustments>> {
    let invalid = || {
        error(
            Code::InvalidValue,
            "expected comma-separated adjustment guides such as adj1:val 6000",
        )
    };
    let limits = GeometryLimits::DEFAULT;
    if input.len() > limits.max_output_bytes || input.split(',').count() > limits.max_guides {
        return Err(invalid());
    }
    validate_text(input)?;
    let mut names = HashSet::new();
    let mut guides = Vec::new();
    for pair in input.split(',') {
        let (name, formula) = pair.split_once(':').ok_or_else(invalid)?;
        let name = name.trim();
        let mut words = formula.split_whitespace();
        if words.next() != Some("val") || !names.insert(name) {
            return Err(invalid());
        }
        let value = words
            .next()
            .and_then(|s| s.parse().ok())
            .ok_or_else(invalid)?;
        if words.next().is_some() {
            return Err(invalid());
        }
        guides.push(Guide::new(name, Formula::literal(value)));
    }
    validate_adjustments(&guides)
        .map_err(|e| crate::Error::new(Code::InvalidValue, e.to_string()))?;
    Ok(Box::new(Adjustments {
        bytes: adjustment_charge(input),
        guides,
    }))
}

pub(super) const FORMAT_BYTES: usize = 64;
pub(super) const fn border_charge(count: usize) -> usize {
    count.saturating_mul(size_of::<(
        litchi_pptx::table::CellEdge,
        Option<litchi_pptx::table::CellBorder>,
    )>())
}

// A batch keeps these for each target, thousands for a large table. Box what
// few edits assign.
const _: () = assert!(size_of::<TextValues>() <= 592);

impl TextValues {
    pub(in crate::format::pptx) fn take_geometry(&mut self) -> Option<Preset> {
        self.geometry.take()
    }

    pub(in crate::format::pptx) fn is_empty(&self) -> bool {
        self.shape_fill.is_none() && !self.has_extended_format() && self.has_no_plain_format()
    }

    /// Whether every assignment is made in the shape's own properties.
    pub(super) fn leaves_text(&self) -> bool {
        !self.has_separate_text() && !self.has_paragraph_or_language() && self.has_no_plain_format()
    }

    fn has_no_plain_format(&self) -> bool {
        self.text.is_none()
            && self.bold.is_none()
            && self.italic.is_none()
            && self.size.is_none()
            && self.color.is_none()
            && self.font.is_none()
            && self.latin.is_none()
            && self.align.is_none()
            && self.underline.is_none()
            && self.strike.is_none()
            && self.fill.is_none()
            && self.valign.is_none()
            && self.margins.iter().all(Option::is_none)
            && self.geometry.is_none()
    }

    /// Whether this assignment changes only the target text.  The signed
    /// cancellation proof can track text plans by their native value; rich
    /// formatting remains eligible for the native patch's own no-op proof.
    pub(in crate::format::pptx) fn is_text_only(&self) -> bool {
        self.text.is_some()
            && self.bold.is_none()
            && self.italic.is_none()
            && self.size.is_none()
            && self.color.is_none()
            && self.font.is_none()
            && self.latin.is_none()
            && !self.has_extended_format()
            && self.align.is_none()
            && self.underline.is_none()
            && self.strike.is_none()
            && self.fill.is_none()
            && self.valign.is_none()
            && self.margins.iter().all(Option::is_none)
            && self.shape_fill.is_none()
            && self.geometry.is_none()
    }

    fn character(&self) -> CharacterFormat<'_> {
        let mut format: CharacterFormat<'_> = self.character;
        format.east_asian = self.east_asian.as_ref().map(|v| v.as_deref());
        format.complex_script = self.complex_script.as_ref().map(|v| v.as_deref());
        format.language = self.language.as_ref().map(|v| v.as_deref());
        if let Some(glyph) = &self.glyph {
            format.glyphs = Some(glyph.format());
        }
        format
    }

    fn leaves_drawing(&self) -> bool {
        let drawing = self.drawing.as_deref();
        drawing.is_none_or(|drawing| *drawing == DrawingFormat::default())
    }

    fn has_extended_format(&self) -> bool {
        self.has_separate_format() || self.has_paragraph_or_language()
    }

    fn has_separate_format(&self) -> bool {
        self.style.is_some() || self.picture.is_some() || self.has_separate_text()
    }

    fn has_separate_text(&self) -> bool {
        self.glyph.is_some()
            || self.cell_style.is_some()
            || self.adjustments.is_some()
            || self.span != [None; 2]
            || !self.borders.is_empty()
            || !self.leaves_drawing()
            || self.frame != TextFrameFormat::default()
            || self.east_asian.is_some()
            || self.complex_script.is_some()
            || self.character != CharacterFormat::default()
    }

    pub(super) fn has_paragraph_or_language(&self) -> bool {
        self.paragraph != ParagraphFormat::default()
            || self.paragraph_language.is_some()
            || self.tabs.is_some()
            || self.language.is_some()
    }

    pub(super) fn assigns_rgb(&self) -> bool {
        self.color.flatten().is_some()
    }

    /// Whether the edit needs the opened package, which owns the image
    /// parts: it assigns a picture fill, or its fill replaces the one in
    /// the shape `xml`.
    pub(in crate::format::pptx) fn edits_images(&self, xml: &[u8]) -> bool {
        self.edits_images_of(|| holds_image(xml))
    }

    /// [`Self::edits_images`], for a target that knows whether its markup
    /// holds an image.
    pub(super) fn edits_images_of(&self, holds_image: impl FnOnce() -> bool) -> bool {
        let paints = self.fill.is_some()
            || self.shape_fill.is_some()
            || self.style.as_ref().is_some_and(|style| {
                style.value.gradient.is_some() || style.value.pattern.is_some()
            });
        self.picture.is_some() || (paints && holds_image())
    }

    pub(super) fn assigns_cell_fill(&self) -> bool {
        self.fill.is_some()
    }

    /// Whether the shape's own properties change, rather than its text.
    pub(super) fn paints_shape(&self) -> bool {
        self.shape_fill.is_some() || self.style.is_some() || self.picture.is_some()
    }

    /// Whether the change is only known once the edit is made: the reader's
    /// model of the text does not tell it.
    pub(super) fn changes_at_commit(&self) -> bool {
        self.has_extended_format()
    }

    /// Whether the separate formats among these assignments can be made
    /// along with other edits. An assignment that the present content of the
    /// target may refuse goes alone, so that the refusal names its key.
    fn joins_edits(&self) -> bool {
        let mut frame = self.frame;
        frame.warp = None;
        let mut character = self.character;
        character.baseline = None;
        let three_d = |style: &ShapeStyle| {
            let mut other = style.clone();
            other.three_d = Default::default();
            other == ShapeStyle::default() && style.three_d.lighting != Some(None)
        };
        self.adjustments.is_none()
            && self.span == [None; 2]
            && self.borders.is_empty()
            && self.leaves_drawing()
            && self.east_asian.is_none()
            && self.complex_script.is_none()
            && frame == TextFrameFormat::default()
            && character == CharacterFormat::default()
            && self
                .style
                .as_ref()
                .is_none_or(|style| three_d(&style.value))
            && self.picture.as_ref().is_none_or(|picture| picture.is_new())
    }

    /// Whether a coalesced formatting run can stage these assignments and
    /// leave cell properties and geometry on their dedicated routes.
    pub(in crate::format::pptx) fn coalescible(&self) -> bool {
        !self.is_empty()
            && self.joins_edits()
            && self.fill.is_none()
            && self.valign.is_none()
            && self.margins.iter().all(Option::is_none)
            && self.geometry.is_none()
    }

    /// Whether a coalesced run can stage these table-cell assignments:
    /// [`Self::coalescible`]'s and the cell's fill, anchor and
    /// insets, whose change the leaf reports. An opacity depends on the
    /// fill the cell already has unless the same edit gives it a color.
    pub(in crate::format::pptx) fn cell_coalescible(&self) -> bool {
        let colored = !matches!(self.fill, None | Some(None | Some(CellFill::None)));
        !self.is_empty()
            && self.span == [None; 2]
            && self.picture.as_ref().is_none_or(|picture| picture.is_new())
            && (colored
                || !self
                    .cell_style
                    .as_ref()
                    .is_some_and(|style| matches!(style.opacity, Some(Some(_)))))
            && self.shape_fill.is_none()
            && self.geometry.is_none()
    }

    /// Whether the assignments change a run, compared with the local
    /// properties the reader gives.
    pub(in crate::format::pptx) fn run_changed(
        &self,
        run: &litchi_drawingml::text::body::Run,
    ) -> bool {
        self.text.as_deref().is_some_and(|text| text != run.text)
            || self.character_changed(&run.properties)
    }

    fn character_changed(&self, properties: &litchi_drawingml::text::body::RunProperties) -> bool {
        fn face(font: &Option<litchi_drawingml::text::body::Font>) -> Option<&str> {
            font.as_ref().map(|font| font.typeface.as_str())
        }
        let color = properties
            .fill
            .as_ref()
            .map(|fill| match fill.solid_color() {
                Some(litchi_drawingml::color::Value::Rgb(rgb)) => {
                    Some(Rgb([rgb.red(), rgb.green(), rgb.blue()]))
                },
                _ => None,
            });
        self.bold.is_some_and(|value| value != properties.bold)
            || self.italic.is_some_and(|value| value != properties.italic)
            || self
                .size
                .is_some_and(|value| value != properties.size.map(|size| size.get()))
            || self.color.is_some_and(|value| match (value, color) {
                (None, None) => false,
                (Some(wanted), Some(Some(current))) => wanted != current,
                _ => true,
            })
            || self
                .underline
                .is_some_and(|value| value != properties.underline)
            || self.strike.is_some_and(|value| value != properties.strike)
            || self
                .latin
                .as_ref()
                .is_some_and(|value| value.as_deref() != face(&properties.latin))
            || self.font.as_ref().is_some_and(|value| {
                let value = value.as_deref();
                value != face(&properties.latin)
                    || value != face(&properties.east_asian)
                    || value != face(&properties.complex_script)
            })
    }

    /// Whether the assignments change a paragraph: its alignment, or any of
    /// its character targets, including the mark of an empty paragraph.
    pub(in crate::format::pptx) fn paragraph_changed(
        &self,
        paragraph: &litchi_drawingml::text::body::Paragraph,
    ) -> bool {
        let runs = Self {
            text: None,
            align: None,
            ..self.clone()
        };
        self.align
            .is_some_and(|value| value != paragraph.properties.alignment)
            || (!runs.is_empty()
                && super::super::text::character_targets(paragraph).any(|target| match target {
                    Some(properties) => runs.character_changed(properties),
                    None => runs.character_changed(&Default::default()),
                }))
    }

    /// The assigned text, if any.
    pub(in crate::format::pptx) fn text(&self) -> Option<&str> {
        self.text.as_deref()
    }

    pub(in crate::format::pptx) fn charge(&self) -> usize {
        let text = |value: &Option<Option<String>>| {
            value
                .as_ref()
                .and_then(Option::as_ref)
                .map_or(0, String::len)
        };
        self.text
            .as_ref()
            .map_or(0, String::len)
            .saturating_add(text(&self.font))
            .saturating_add(text(&self.latin))
            .saturating_add(text(&self.east_asian))
            .saturating_add(text(&self.complex_script))
            .saturating_add(text(&self.language))
            .saturating_add(text(&self.paragraph_language))
            .saturating_add(self.tabs.as_deref().map_or(0, size_of_val))
            .saturating_add(self.adjustments.as_ref().map_or(0, |a| a.bytes))
            .saturating_add(self.style.as_ref().map_or(0, |s| s.bytes))
            .saturating_add(self.picture.as_ref().map_or(0, |p| p.charge()))
            .saturating_add(self.glyph.as_ref().map_or(0, |g| g.charge()))
            .saturating_add(border_charge(self.borders.len()))
            .saturating_add(FORMAT_BYTES)
    }

    pub(in crate::format::pptx) fn properties(&self) -> TextProperties<'_> {
        // `run[N]` and `linebreak[N]` count their own kind of run alone.
        let mut properties = TextProperties::default()
            .with_kind_position()
            .with_character_format(self.character())
            .with_text_frame(self.frame)
            .with_paragraph_format(self.paragraph);
        if let Some(drawing) = &self.drawing {
            properties = properties.with_drawing_format(**drawing);
        }
        if let Some(style) = &self.cell_style {
            properties = properties.with_cell_style(style);
        }
        if self.include_paragraph_mark {
            properties = properties.with_empty_paragraph_mark();
        }
        if let Some(lang) = &self.paragraph_language {
            properties = properties.with_paragraph_language(lang.as_deref());
        }
        if let Some(tabs) = &self.tabs {
            properties = properties.with_tab_stops(tabs);
        }
        if let Some(style) = &self.style {
            properties = properties.with_shape_style(&style.value);
        }
        if let Some(picture) = &self.picture {
            properties = properties.with_picture_fill(picture.value());
        }
        if let Some(text) = &self.text {
            properties = properties.with_text(text);
        }
        if let Some(value) = self.bold {
            properties = properties.with_bold(value);
        }
        if let Some(value) = self.italic {
            properties = properties.with_italic(value);
        }
        if let Some(value) = self.size {
            properties = properties.with_size(value);
        }
        if let Some(value) = self.color {
            properties = properties.with_color(value);
        }
        if let Some(value) = &self.font {
            properties = properties.with_font(value.as_deref());
        }
        if let Some(value) = &self.latin {
            properties = properties.with_latin(value.as_deref());
        }
        if let Some(value) = self.align {
            properties = properties.with_align(value);
        }
        if let Some(value) = self.underline {
            properties = properties.with_underline(value);
        }
        if let Some(value) = self.strike {
            properties = properties.with_strike(value);
        }
        if let Some(value) = self.fill {
            properties = properties.with_fill(value);
        }
        properties = properties.with_cell_borders(&self.borders);
        if let Some(value) = self.valign {
            properties = properties.with_cell_anchor(value);
        }
        for (margin, value) in CellMargin::ALL.into_iter().zip(self.margins) {
            if let Some(value) = value {
                properties = properties.with_cell_margin(margin, value);
            }
        }
        if let Some(value) = self.shape_fill {
            properties = properties.with_shape_fill(value);
        }
        if let Some(values) = &self.adjustments {
            properties = properties.with_adjustments(&values.guides);
        }
        if let Some(value) = self.geometry {
            properties = properties.with_geometry(value);
        }
        properties
    }

    /// Whether `setter` already has an assignment.
    pub(in crate::format::pptx) fn has(&self, setter: TextSetter) -> bool {
        match setter {
            TextSetter::Text => self.text.is_some(),
            TextSetter::Bold => self.bold.is_some(),
            TextSetter::Italic => self.italic.is_some(),
            TextSetter::Size => self.size.is_some(),
            TextSetter::Color => self.color.is_some(),
            TextSetter::Font => self.font.is_some(),
            TextSetter::FontLatin => self.latin.is_some(),
            TextSetter::FontEa => self.east_asian.is_some(),
            TextSetter::FontCs => self.complex_script.is_some(),
            TextSetter::Lang => self.language.is_some(),
            TextSetter::ParagraphLang => self.paragraph_language.is_some(),
            TextSetter::Tabs => self.tabs.is_some(),
            TextSetter::Level => self.paragraph.level.is_some(),
            TextSetter::Spacing => self.character.spacing.is_some(),
            TextSetter::Kern => self.character.kerning.is_some(),
            TextSetter::Cap => self.character.caps.is_some(),
            TextSetter::Baseline => self.character.baseline.is_some(),
            TextSetter::Highlight => self.character.highlight.is_some(),
            TextSetter::Indent => self.paragraph.indent.is_some(),
            TextSetter::MarginLeft => self.paragraph.margin_left.is_some(),
            TextSetter::MarginRight => self.paragraph.margin_right.is_some(),
            TextSetter::Direction => self.paragraph.rtl.is_some(),
            TextSetter::LineSpacing | TextSetter::ParagraphSpacing => {
                self.paragraph.line_spacing.is_some()
            },
            TextSetter::SpaceBefore => self.paragraph.space_before.is_some(),
            TextSetter::SpaceAfter => self.paragraph.space_after.is_some(),
            TextSetter::List => self.paragraph.list.is_some(),
            TextSetter::BodyAnchor => self.frame.anchor.is_some(),
            TextSetter::BodyDirection => self.frame.direction.is_some(),
            TextSetter::Wrap => self.frame.wrap.is_some(),
            TextSetter::Columns => self.frame.columns.is_some(),
            TextSetter::Insets => self.frame.insets.is_some(),
            TextSetter::AutoFit => self.frame.autofit.is_some(),
            TextSetter::FontScale => self.frame.font_scale.is_some(),
            TextSetter::LineReduction => self.frame.line_reduction.is_some(),
            TextSetter::TextWarp => self.frame.warp.is_some(),
            TextSetter::TextFill => self.glyph.as_ref().is_some_and(|g| g.has_fill()),
            TextSetter::CellOpacity => self
                .cell_style
                .as_ref()
                .is_some_and(|s| s.opacity.is_some()),
            TextSetter::CellBevel => self.cell_style.as_ref().is_some_and(|s| s.bevel.is_some()),
            TextSetter::Picture(part) => self.picture.as_ref().is_some_and(|p| p.has(part)),
            TextSetter::TextOutline(part) => self.glyph.as_ref().is_some_and(|g| g.has(part)),
            TextSetter::Script(_) => self.character.baseline.is_some(),
            TextSetter::Style(key) => self.style.as_ref().is_some_and(|s| s.has(key)),
            TextSetter::Drawing(key) => self.drawing.as_deref().is_some_and(|d| key.assigned(d)),
            TextSetter::Align => self.align.is_some(),
            TextSetter::Fill => self.fill.is_some(),
            TextSetter::Underline => self.underline.is_some(),
            TextSetter::Strike => self.strike.is_some(),
            TextSetter::Valign => self.valign.is_some(),
            TextSetter::Span(i) => self.span[usize::from(i % 2)].is_some(),
            TextSetter::Border(edge) => self
                .borders
                .iter()
                .any(|(assigned, _)| super::super::borders::edges(edge).contains(assigned)),
            TextSetter::Margin(margin) => self.margins[margin as usize].is_some(),
            TextSetter::Padding => {
                self.margins[0].is_some()
                    || self.margins[1].is_some()
                    || self.margins[2].is_some()
                    || self.margins[3].is_some()
            },
            TextSetter::ShapeFill => self.shape_fill.is_some(),
            TextSetter::Adjustments => self.adjustments.is_some(),
            TextSetter::Geometry => self.geometry.is_some(),
            TextSetter::Click(_) => false,
        }
    }

    /// Record one coerced assignment.
    pub(in crate::format::pptx) fn stage(
        &mut self,
        setter: TextSetter,
        value: Option<Scalar<'_>>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let owned = |value: &str| -> Result<String> {
            bound(
                LimitKind::StagedBytes,
                value.len(),
                limits.max_staged_bytes(),
            )?;
            validate_text(value)?;
            let mut owned = String::new();
            owned.try_reserve_exact(value.len()).map_err(allocation)?;
            owned.push_str(value);
            Ok(owned)
        };
        match setter {
            // Click actions are split off before text admission
            // and written through the hyperlink verbs.
            TextSetter::Click(_) => {
                return Err(crate::Error::new(
                    Code::InternalError,
                    "a click action reached the text edit",
                ));
            },
            TextSetter::Text => {
                let text = match value {
                    Some(Scalar::Text(text)) => text,
                    None => "",
                    _ => unreachable!("text coercion"),
                };
                self.text = Some(owned(text)?);
            },
            TextSetter::Bold | TextSetter::Italic => {
                let flag = match value {
                    Some(Scalar::Bool(flag)) => Some(flag),
                    None => None,
                    _ => unreachable!("boolean coercion"),
                };
                if setter == TextSetter::Bold {
                    self.bold = Some(flag);
                } else {
                    self.italic = Some(flag);
                }
            },
            TextSetter::Size => {
                self.size = Some(match value {
                    Some(Scalar::Length(length)) => Some(font_size(length.points())?),
                    None => None,
                    _ => unreachable!("font size coercion"),
                });
            },
            TextSetter::Color => {
                self.color = Some(match value {
                    Some(Scalar::Color(color)) => {
                        let (rgb, alpha) = rgb(&color)?;
                        self.character.color_alpha = alpha;
                        Some(rgb)
                    },
                    None => None,
                    _ => unreachable!("colour coercion"),
                });
            },
            TextSetter::Fill => {
                self.fill = Some(match value {
                    Some(Scalar::Color(color)) => Some(cell_fill(&color)?),
                    None => None,
                    _ => unreachable!("colour coercion"),
                });
            },
            TextSetter::Underline => {
                self.underline = Some(match value {
                    Some(Scalar::Token(token)) => Some(underline(token)?),
                    None => None,
                    _ => unreachable!("underline coercion"),
                });
            },
            TextSetter::Strike => {
                self.strike = Some(match value {
                    Some(Scalar::Token(token)) => Some(match token {
                        "single" => Strike::Single,
                        "double" => Strike::Double,
                        "none" => Strike::None,
                        _ => {
                            return Err(error(Code::InvalidValue, "unknown strike")
                                .with_property_wire("strike"));
                        },
                    }),
                    None => None,
                    _ => unreachable!("strike coercion"),
                });
            },
            TextSetter::Valign => {
                self.valign = Some(match value {
                    Some(Scalar::Token(token)) => Some(match token {
                        "top" => Anchor::Top,
                        "center" => Anchor::Center,
                        "bottom" => Anchor::Bottom,
                        _ => {
                            return Err(error(Code::InvalidValue, "unknown vertical alignment")
                                .with_property_wire("valign"));
                        },
                    }),
                    None => None,
                    _ => unreachable!("anchor coercion"),
                });
            },
            TextSetter::Span(i) => {
                let Some(Scalar::Int(v)) = value else {
                    unreachable!("cell span coercion")
                };
                // merge.right counts neighbours. All other spans include the anchor.
                if self.span[usize::from(i % 2)]
                    .replace(v as u16 + u16::from(i == 2))
                    .is_some()
                {
                    return Err(error(Code::InvalidValue, "a cell span was assigned twice"));
                }
            },
            TextSetter::Border(edge) => {
                let border = value.map(super::super::borders::parse).transpose()?;
                for side in super::super::borders::edges(edge) {
                    if let Some((_, old)) = self.borders.iter_mut().find(|(s, _)| s == side) {
                        if edge.is_some() {
                            *old = border;
                        }
                    } else {
                        self.borders.push((*side, border));
                    }
                }
            },
            TextSetter::Margin(_) | TextSetter::Padding => {
                let inset = match value {
                    Some(Scalar::Length(length)) => {
                        let emu = length.emu();
                        if emu < 0 {
                            return Err(error(
                                Code::InvalidValue,
                                "a cell inset cannot be negative",
                            )
                            .with_property_wire("padding"));
                        }
                        Some(emu)
                    },
                    None => None,
                    _ => unreachable!("inset coercion"),
                };
                // `padding` and one side's key name the same inset.
                if self.has(setter) {
                    return Err(error(
                        Code::InvalidArgument,
                        "a cell inset was assigned more than once",
                    )
                    .with_property_wire("padding"));
                }
                match setter {
                    TextSetter::Margin(margin) => self.margins[margin as usize] = Some(inset),
                    _ => self.margins = [Some(inset); 4],
                }
            },
            TextSetter::Font
            | TextSetter::FontLatin
            | TextSetter::FontEa
            | TextSetter::FontCs
            | TextSetter::Lang
            | TextSetter::ParagraphLang => {
                let face = match value {
                    Some(Scalar::Text(face)) => Some(owned(face)?),
                    None => None,
                    _ => unreachable!("typeface coercion"),
                };
                match setter {
                    TextSetter::Font => self.font = Some(face),
                    TextSetter::FontLatin => {
                        self.latin = Some(face);
                    },
                    TextSetter::FontEa => self.east_asian = Some(face),
                    TextSetter::FontCs => self.complex_script = Some(face),
                    TextSetter::ParagraphLang => self.paragraph_language = Some(face),
                    _ => self.language = Some(face),
                }
                for script in [&self.latin, &self.east_asian, &self.complex_script]
                    .into_iter()
                    .flatten()
                {
                    if self.font.as_ref().is_some_and(|all| all != script) {
                        return Err(error(
                            Code::InvalidValue,
                            "the script typeface conflicts with font",
                        ));
                    }
                }
            },
            TextSetter::Spacing => {
                self.character.spacing = Some(match value {
                    Some(Scalar::Number(n)) => Some(
                        TextPoint::new(scaled(n, 100.0, -400_000, 400_000)?)
                            .map_err(|_| invalid_format())?,
                    ),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Baseline => {
                self.character.baseline = Some(match value {
                    Some(Scalar::Text(s)) => Some(baseline(s)?),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Kern => {
                self.character.kerning = Some(match value {
                    Some(Scalar::Int(n)) => Some(u32::try_from(n).map_err(|_| invalid_format())?),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Cap => {
                self.character.caps = Some(match value {
                    Some(Scalar::Token(s)) => Some(s.parse().map_err(|_| invalid_format())?),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Highlight => {
                self.character.highlight = Some(match value {
                    Some(Scalar::Color(color)) => {
                        let (rgb, alpha) = rgb(&color)?;
                        self.character.highlight_alpha = alpha;
                        Some(rgb)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Level => {
                self.paragraph.level = Some(match value {
                    Some(Scalar::Int(level)) => {
                        Some(u8::try_from(level).map_err(|_| invalid_format())?)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Tabs => self.tabs = Some(tab_stops(value)?),
            TextSetter::Indent => {
                self.paragraph.indent = Some(match value {
                    Some(Scalar::Length(length)) => {
                        Some(i32::try_from(length.emu()).map_err(|_| invalid_format())?)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::MarginLeft => {
                self.paragraph.margin_left = Some(match value {
                    Some(Scalar::Length(length)) => {
                        Some(i32::try_from(length.emu()).map_err(|_| invalid_format())?)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::MarginRight => {
                self.paragraph.margin_right = Some(match value {
                    Some(Scalar::Length(length)) => {
                        Some(i32::try_from(length.emu()).map_err(|_| invalid_format())?)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::Direction => {
                self.paragraph.rtl = Some(match value {
                    Some(Scalar::Token(token)) => Some(token == "rtl"),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::LineSpacing | TextSetter::ParagraphSpacing => {
                self.paragraph.line_spacing = Some(match value {
                    Some(Scalar::Text(s)) => Some(line_spacing(s.trim(), setter)?),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::SpaceBefore => {
                self.paragraph.space_before = Some(match value {
                    Some(Scalar::Length(length)) => {
                        Some(scaled(length.points(), 100.0, 0, 158_400)? as u32)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::SpaceAfter => {
                self.paragraph.space_after = Some(match value {
                    Some(Scalar::Length(length)) => {
                        Some(scaled(length.points(), 100.0, 0, 158_400)? as u32)
                    },
                    None => None,
                    _ => unreachable!("registry value type"),
                });
            },
            TextSetter::List => {
                self.paragraph.list = Some(match value {
                    Some(Scalar::Text(s)) => Some(list_style(s)?),
                    None => None,
                    _ => unreachable!("registry value type"),
                });
                // A numbering kind, as getters report it, is already met by
                // any punctuation of that kind.
                self.paragraph.keep_numbering_punctuation = matches!(
                    value,
                    Some(Scalar::Text(
                        "numbered"
                            | "alpha"
                            | "alphaLc"
                            | "alphaUc"
                            | "roman"
                            | "romanLc"
                            | "romanUc"
                    ))
                );
            },
            TextSetter::BodyAnchor => {
                self.frame.anchor = Some(match value {
                    Some(Scalar::Token(v)) => Some(match v {
                        "top" => Anchor::Top,
                        "center" => Anchor::Center,
                        "bottom" => Anchor::Bottom,
                        _ => return Err(invalid_format()),
                    }),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::BodyDirection => {
                self.frame.direction = Some(match value {
                    Some(Scalar::Token(v)) => Some(match v {
                        "horizontal" => Direction::Horizontal,
                        "vertical90" => Direction::Vertical,
                        "vertical270" => Direction::Vertical270,
                        "stacked" => Direction::WordArtVertical,
                        s => s.parse().map_err(|_| invalid_format())?,
                    }),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::Wrap => {
                self.frame.wrap = Some(match value {
                    Some(Scalar::Bool(v)) => Some(if v { Wrap::Square } else { Wrap::None }),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::Columns => {
                self.frame.columns = Some(match value {
                    Some(Scalar::Int(v)) => Some(
                        Columns::new(u8::try_from(v).map_err(|_| invalid_format())?)
                            .map_err(|_| invalid_format())?,
                    ),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::Insets => {
                self.frame.insets = Some(match value {
                    Some(Scalar::Text(v)) => Some(insets(v)?),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::AutoFit => {
                self.frame.autofit = Some(match value {
                    Some(Scalar::Token(v)) => Some(match v {
                        "none" => Autofit::None,
                        "shape" => Autofit::Shape,
                        "normal" => Autofit::Normal,
                        _ => return Err(invalid_format()),
                    }),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::FontScale => {
                self.frame.font_scale = Some(match value {
                    Some(Scalar::Text(v)) => Some(percent(v)?),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::LineReduction => {
                self.frame.line_reduction = Some(match value {
                    Some(Scalar::Text(v)) => Some(percent_input(v.trim(), 0, 13_200_000)? as u32),
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::TextFill => {
                let color = match value {
                    Some(Scalar::Text(text)) => {
                        if self.glyph.get_or_insert_default().stage_fill(text)? {
                            return Ok(());
                        }
                        let color = Color::parse(text.trim(), ColorContext::Drawing)
                            .map_err(|_| invalid_format())?;
                        Some(Scalar::Color(color))
                    },
                    None => None,
                    _ => unreachable!("text coercion"),
                };
                self.stage(TextSetter::Color, color, limits)?;
            },
            TextSetter::CellOpacity => {
                let opacity = match value {
                    None => None,
                    Some(Scalar::Number(n)) if (0.0..=1.0).contains(&n) => {
                        Some((n * 100_000.0).round() as u32)
                    },
                    Some(Scalar::Number(n)) if (2.0..=100.0).contains(&n) => {
                        Some((n * 1000.0).round() as u32)
                    },
                    _ => {
                        return Err(error(
                            Code::InvalidValue,
                            "use an opacity from 0 to 1, or a percentage from 2 to 100",
                        ));
                    },
                };
                self.cell_style.get_or_insert_default().opacity = Some(opacity);
            },
            TextSetter::CellBevel => {
                let text = match value {
                    Some(Scalar::Text(text)) if !text.trim().eq_ignore_ascii_case("none") => {
                        Some(text.trim())
                    },
                    _ => None,
                };
                let bevel = text.map(|text| {
                    super::super::style::bevel(text).ok_or_else(|| {
                        error(
                            Code::InvalidValue,
                            "use a bevel preset such as circle, or preset-widthPt-heightPt",
                        )
                    })
                });
                self.cell_style.get_or_insert_default().bevel = Some(bevel.transpose()?);
            },
            TextSetter::Picture(part) => {
                self.picture
                    .get_or_insert_default()
                    .stage(part, value, limits)?;
            },
            TextSetter::TextOutline(part) => {
                self.glyph
                    .get_or_insert_default()
                    .stage_outline(part, value)?;
            },
            TextSetter::Script(offset) => {
                self.character.baseline = Some(match value {
                    Some(Scalar::Bool(true)) => Some(offset),
                    _ => None,
                });
            },
            TextSetter::TextWarp => {
                self.frame.warp = Some(match value {
                    Some(Scalar::Text(v)) => super::super::style::text_warp(v.trim())?,
                    None => None,
                    _ => unreachable!("text frame registry type"),
                });
            },
            TextSetter::Style(key) => self.style.get_or_insert_default().stage(key, value)?,
            TextSetter::Drawing(key) => key.stage(self.drawing.get_or_insert_default(), value)?,
            TextSetter::ShapeFill if matches!(value, Some(Scalar::Text(text)) if super::paint::is_gradient(text)) =>
            {
                self.style
                    .get_or_insert_default()
                    .stage(super::super::spec::ShapeKey::Gradient, value)?;
            },
            TextSetter::ShapeFill => {
                self.shape_fill = Some(match value {
                    Some(Scalar::Text(text)) => Some(shape_fill(text)?),
                    None => None,
                    _ => unreachable!("shape fill coercion"),
                });
            },
            TextSetter::Adjustments => {
                if value.is_none() {
                    self.adjustments = Some(Box::default());
                    return Ok(());
                }
                let Some(Scalar::Text(input)) = value else {
                    unreachable!("adjustment coercion")
                };
                bound(
                    LimitKind::StagedBytes,
                    adjustment_charge(input),
                    limits.max_staged_bytes(),
                )?;
                self.adjustments = Some(adjustments(input)?);
            },
            TextSetter::Geometry => {
                let Some(Scalar::Text(token)) = value else {
                    unreachable!("geometry coercion admits no clear")
                };
                self.geometry = Some(geometry(token)?);
            },
            TextSetter::Align => {
                self.align = Some(match value {
                    Some(Scalar::Token(token)) => Some(alignment(token)?),
                    None => None,
                    _ => unreachable!("alignment coercion"),
                });
            },
        }
        self.character()
            .validate()
            .and_then(|()| self.paragraph.validate())
            .and_then(|()| self.frame.validate())
            .map_err(|e| crate::Error::new(Code::InvalidValue, e.to_string()))?;
        Ok(())
    }
}

fn invalid_format() -> crate::Error {
    error(
        Code::InvalidValue,
        "text formatting value is outside its DrawingML domain",
    )
}

fn scaled(value: f64, scale: f64, min: i32, max: i32) -> Result<i32> {
    let value = value * scale;
    if !(f64::from(min)..=f64::from(max)).contains(&value) {
        return Err(invalid_format());
    }
    Ok(value.round() as i32)
}

fn percent(s: &str) -> Result<u32> {
    Ok(percent_input(s.trim(), 0, 100_000)? as u32)
}

// Unqualified editor values are whole percentages. Only the explicit
// percent form shares the XML wire units.
fn percent_input(s: &str, min: i32, max: i32) -> Result<i32> {
    if s.ends_with('%') {
        return litchi_drawingml::lexical::percentage_in(s, min, max).map_err(|_| invalid_format());
    }
    scaled(
        litchi_drawingml::lexical::number(s).map_err(|_| invalid_format())?,
        1000.0,
        min,
        max,
    )
}

fn insets(s: &str) -> Result<[i32; 4]> {
    let mut sides = [0; 4];
    let mut count = 0;
    for value in s.split(',') {
        let slot = sides.get_mut(count).ok_or_else(invalid_format)?;
        let length = crate::value::Length::parse(value.trim()).map_err(|_| invalid_format())?;
        *slot = i32::try_from(length.emu()).map_err(|_| invalid_format())?;
        count += 1;
    }
    match count {
        1 => Ok([sides[0]; 4]),
        4 => Ok(sides),
        _ => Err(invalid_format()),
    }
}

fn baseline(value: &str) -> Result<i32> {
    match value.trim() {
        "super" => Ok(30_000),
        "sub" => Ok(-25_000),
        "false" | "none" => Ok(0),
        s => percent_input(s, i32::MIN, i32::MAX),
    }
}

/// A shape fill: `none`, or a colour in the drawing vocabulary that the
/// native writer can store (RGB with optional alpha).
pub(in crate::format::pptx) fn shape_fill(text: &str) -> Result<ShapeFill> {
    if text.trim().eq_ignore_ascii_case("none") {
        return Ok(ShapeFill::None);
    }
    let color = Color::parse(text, ColorContext::Drawing).map_err(|_| {
        error(Code::InvalidValue, "a shape fill is `none` or a colour")
            .with_property_wire("fill")
            .with_suggestion("use none, a hex colour such as 1F4E79, or a colour name")
    })?;
    let (color, alpha) = rgb(&color).map_err(|error| error.with_property_wire("fill"))?;
    Ok(match alpha {
        Some(a) => ShapeFill::Rgba(color, a),
        None => ShapeFill::Solid(color),
    })
}

/// A preset geometry token (`ST_ShapeType`), matched as OfficeCLI matches
/// it: exactly, then ignoring ASCII case.
fn geometry(token: &str) -> Result<Preset> {
    let token = token.trim();
    token
        .parse::<Preset>()
        .ok()
        .or_else(|| {
            Preset::ALL
                .into_iter()
                .find(|preset| preset.token().eq_ignore_ascii_case(token))
        })
        .ok_or_else(|| {
            let error =
                error(Code::InvalidValue, "unknown preset geometry").with_property_wire("geometry");
            match crate::value::suggest::nearest_keyed(
                token,
                Preset::ALL
                    .into_iter()
                    .map(|preset| (preset.token(), preset.token())),
            ) {
                Some(name) => error.with_suggestion(format!("did you mean '{name}'?")),
                None => error,
            }
        })
}

fn font_size(points: f64) -> Result<u32> {
    let hundredths = (points * 100.0).round();
    if !(f64::from(litchi_pptx::opened::MIN_FONT_SIZE)
        ..=f64::from(litchi_pptx::opened::MAX_FONT_SIZE))
        .contains(&hundredths)
    {
        return Err(error(
            Code::InvalidValue,
            "font size must be between 1pt and 4000pt",
        )
        .with_property_wire("size"));
    }
    Ok(hundredths as u32)
}

fn rgb(color: &Color) -> Result<(Rgb, Option<u8>)> {
    match color.base() {
        Base::Rgb(value) if color.transforms().is_empty() => Ok((
            Rgb([value.red(), value.green(), value.blue()]),
            (value.alpha() != 255).then_some(value.alpha()),
        )),
        _ => Err(error(
            Code::UnsupportedProperty,
            "only RGB colours without transforms are writable",
        )
        .with_suggestion("use a hex colour such as 1F4E79")),
    }
}

/// A table cell fill colour: RGB, or a theme colour without
/// transforms.
pub(in crate::format::pptx) fn cell_fill(color: &Color) -> Result<CellFill> {
    if let Base::Scheme(scheme) = color.base()
        && color.transforms().is_empty()
    {
        return Ok(CellFill::Scheme(drawing_scheme(scheme)));
    }
    rgb(color)
        .map(|(rgb, alpha)| match alpha {
            Some(a) => CellFill::Rgba(rgb, a),
            None => CellFill::Rgb(rgb),
        })
        .map_err(|error| {
            error.with_property_wire("fill").with_suggestion(
                "use a hex colour such as 1F4E79, a theme colour such as accent1, or none",
            )
        })
}

/// The `DrawingML` token of a theme colour.
fn drawing_scheme(scheme: crate::value::Scheme) -> litchi_drawingml::color::Scheme {
    use crate::value::Scheme;
    use litchi_drawingml::color::Scheme as Drawing;
    match scheme {
        Scheme::Background1 => Drawing::Background,
        Scheme::Text1 => Drawing::Text,
        Scheme::Background2 => Drawing::Background2,
        Scheme::Text2 => Drawing::Text2,
        Scheme::Accent1 => Drawing::Accent1,
        Scheme::Accent2 => Drawing::Accent2,
        Scheme::Accent3 => Drawing::Accent3,
        Scheme::Accent4 => Drawing::Accent4,
        Scheme::Accent5 => Drawing::Accent5,
        Scheme::Accent6 => Drawing::Accent6,
        Scheme::Hyperlink => Drawing::Hyperlink,
        Scheme::FollowedHyperlink => Drawing::FollowedHyperlink,
        Scheme::Placeholder => Drawing::Placeholder,
        Scheme::Dark1 => Drawing::Dark1,
        Scheme::Light1 => Drawing::Light1,
        Scheme::Dark2 => Drawing::Dark2,
        Scheme::Light2 => Drawing::Light2,
    }
}

/// An underline token, as OfficeCLI names it.
fn underline(token: &str) -> Result<Underline> {
    Ok(match token {
        "none" => Underline::None,
        "single" => Underline::Single,
        "double" => Underline::Double,
        "words" => Underline::Words,
        "heavy" => Underline::Heavy,
        "dotted" => Underline::Dotted,
        "dottedHeavy" => Underline::DottedHeavy,
        "dash" => Underline::Dash,
        "dashHeavy" => Underline::DashHeavy,
        "dashLong" => Underline::DashLong,
        "dashLongHeavy" => Underline::DashLongHeavy,
        "dotDash" => Underline::DotDash,
        "dotDashHeavy" => Underline::DotDashHeavy,
        "dotDotDash" => Underline::DotDotDash,
        "dotDotDashHeavy" => Underline::DotDotDashHeavy,
        "wavy" => Underline::Wavy,
        "wavyHeavy" => Underline::WavyHeavy,
        "wavyDbl" => Underline::WavyDouble,
        _ => {
            return Err(
                error(Code::InvalidValue, "unknown underline").with_property_wire("underline")
            );
        },
    })
}

fn alignment(token: &str) -> Result<Alignment> {
    Ok(match token {
        "left" => Alignment::Left,
        "center" => Alignment::Center,
        "right" => Alignment::Right,
        "justify" => Alignment::Justified,
        "justLow" => Alignment::JustifiedLow,
        "dist" => Alignment::Distributed,
        "thaiDist" => Alignment::ThaiDistributed,
        _ => return Err(error(Code::InvalidValue, "unknown alignment").with_property_wire("align")),
    })
}

pub(super) fn admit<const N: usize, const A: usize>(
    table: &Table<TextSetter, N, A>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<TextValues> {
    let values = admit_for(table, props, Operation::Set, limits)?;
    if values.is_empty() {
        return Err(error(
            Code::InvalidArgument,
            "no text property was assigned",
        ));
    }
    Ok(values)
}

/// Admit `props` for `operation` through `table`: `set` or, for a new
/// paragraph or run, `add`. An empty payload is admitted.
pub(in crate::format::pptx) fn admit_for<const N: usize, const A: usize>(
    table: &Table<TextSetter, N, A>,
    props: &Props<'_>,
    operation: Operation,
    limits: &SemanticLimits,
) -> Result<TextValues> {
    admit_resolved(&|key| table.resolve(key), props, operation, limits)
}

// Cell, paragraph and run replay use the same validation and staging.
// Only the property lookup depends on the registry's array lengths.
#[inline(never)]
fn admit_resolved<'a>(
    resolve: &dyn Fn(&str) -> Result<(usize, &'a crate::registry::Entry<TextSetter>)>,
    props: &Props<'_>,
    operation: Operation,
    limits: &SemanticLimits,
) -> Result<TextValues> {
    let mut values = TextValues::default();
    let mut seen = 0_u64;
    for (key, value) in props.iter() {
        let (index, entry) = resolve(key.as_str()).map_err(|error| {
            error
                .with_format(litchi_core::FileFormat::Pptx)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let bit = 1_u64 << index;
        if seen & bit != 0 {
            return Err(error(
                Code::InvalidArgument,
                "a text property was assigned more than once",
            )
            .with_property_wire(entry.spec.name));
        }
        seen |= bit;
        // OfficeCLI's `fill=none` is an explicit no-fill, not a colour.
        if matches!(entry.access, crate::registry::Access::Set(TextSetter::Fill))
            && matches!(value, crate::PropValue::Text(text) if text.trim().eq_ignore_ascii_case("none"))
        {
            values.fill = Some(Some(CellFill::None));
            continue;
        }
        if matches!(entry.access, crate::registry::Access::Set(TextSetter::Fill))
            && let Some(fill) = super::paint::cell_gradient(value)
        {
            values.fill = Some(Some(fill.map_err(|e| e.with_property_wire(key.as_str()))?));
            continue;
        }
        let prepared = entry.prepare(operation, value, |setter, value| {
            values.stage(setter, value, limits)
        });
        prepared.map_err(|e| super::property_error(e, key.as_str()))?;
    }
    Ok(values)
}

impl Pptx {
    /// Set rich text properties on paragraphs, runs or table cells.
    pub(super) fn set_text(
        &self,
        target: TargetArg<'_>,
        kind: TextKind,
        props: &Props<'_>,
        limits: &SemanticLimits,
        include_paragraph_mark: bool,
    ) -> Result<Commit> {
        let mut values = match kind {
            TextKind::Paragraph => admit(&PARAGRAPH_WRITE_TABLE, props, limits)?,
            TextKind::Run => admit(&RUN_WRITE_TABLE, props, limits)?,
            TextKind::Cell => admit(&CELL_WRITE_TABLE, props, limits)?,
        };
        if kind == TextKind::Run
            && values
                .text
                .as_deref()
                .is_some_and(|text| text.contains(['\n', '\r']))
        {
            return Err(
                error(Code::InvalidValue, "run text cannot contain a line break")
                    .with_property_wire("text"),
            );
        }
        let area = values
            .span
            .iter()
            .map(|n| usize::from(n.unwrap_or(1)))
            .product::<usize>();
        let per_target = values
            .charge()
            .saturating_add((area - 1).saturating_mul(FORMAT_BYTES));
        // `(notes page, slide, target)`: a notes body's text is edited in
        // its notes part.
        let mut targets: Vec<(bool, usize, TextTarget)> = Vec::new();
        let mut seen = HashSet::new();
        let mut append = |node: crate::format::pptx::Node<'_>| -> Result<()> {
            // Display can omit individual malformed scalars. A changed
            // paragraph or run still needs the strict body used to index
            // these targets in a coalesced edit.
            if let Item::Paragraph(text) | Item::Run(text) | Item::LineBreak(text) = node.item()
                && let Some((row, column)) = text.cell.get()
            {
                let table = text.shape.table_index()?;
                if let Some(cell) = table.cell(row as usize, column as usize)? {
                    cell.text_body()?;
                }
            }
            let (container, target) = match (kind, node.item()) {
                (TextKind::Paragraph, Item::Paragraph(text)) => (
                    text.shape.container,
                    match text.cell.get() {
                        Some((row, column)) => TextTarget::CellParagraph {
                            shape: text.shape.handle.position(),
                            row: Position::new(row as usize),
                            column: Position::new(column as usize),
                            paragraph: Position::new(text.paragraph as usize),
                        },
                        None => TextTarget::Paragraph {
                            shape: text.shape.handle.position(),
                            paragraph: Position::new(text.paragraph as usize),
                        },
                    },
                ),
                (TextKind::Run, Item::Run(text) | Item::LineBreak(text)) => (
                    text.shape.container,
                    match text.cell.get() {
                        Some((row, column)) => TextTarget::CellRun {
                            shape: text.shape.handle.position(),
                            row: Position::new(row as usize),
                            column: Position::new(column as usize),
                            paragraph: Position::new(text.paragraph as usize),
                            run: Position::new(text.run as usize),
                        },
                        None => TextTarget::Run {
                            shape: text.shape.handle.position(),
                            paragraph: Position::new(text.paragraph as usize),
                            run: Position::new(text.run as usize),
                        },
                    },
                ),
                (TextKind::Cell, Item::Cell(cell)) => {
                    let shape = cell.table.handle.position();
                    let row = Position::new(cell.row as usize);
                    let column = Position::new(cell.column as usize);
                    let target = match values.span {
                        [None, None] => TextTarget::Cell { shape, row, column },
                        [columns, rows] => TextTarget::CellMerge {
                            shape,
                            row,
                            column,
                            columns: columns.unwrap_or(1),
                            rows: rows.unwrap_or(1),
                        },
                    };
                    (cell.table.container, target)
                },
                _ => {
                    return Err(error(
                        Code::UnsupportedCapability,
                        "the selected element does not take these text properties",
                    ));
                },
            };
            let (notes, slide) = match (container.slide(), container.notes()) {
                (Some(slide), _) => (false, slide),
                (None, Some(slide)) => (true, slide),
                (None, None) => {
                    return Err(error(
                        Code::UnsupportedCapability,
                        "master and layout text writes are not integrated",
                    ));
                },
            };
            let key = (notes, slide, target);
            if seen.contains(&key) {
                return Ok(());
            }
            let count = targets.len().saturating_add(1);
            bound(
                LimitKind::ExpandedTargets,
                count.saturating_mul(area),
                limits.max_expanded_targets(),
            )?;
            bound(
                LimitKind::StagedBytes,
                count.saturating_mul(per_target),
                limits.max_staged_bytes(),
            )?;
            targets.try_reserve(1).map_err(allocation)?;
            seen.try_reserve(1).map_err(allocation)?;
            seen.insert(key);
            targets.push((notes, slide as usize, target));
            Ok(())
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            let node = crate::path::resolve::get(&nav, path).map_err(|err| {
                // Duplicate literal run properties can prevent navigation
                // itself. Preserve the admission error for an extended key
                // whose physical owner cannot be established.
                if kind == TextKind::Run
                    && values.has_extended_format()
                    && err.code() == Code::InvalidValue
                {
                    error(
                        Code::UnsupportedProperty,
                        "character formatting requires an unambiguous DrawingML run",
                    )
                } else {
                    err
                }
            })?;
            append(node)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Err(error(
                    Code::InvalidSelector,
                    "mutation selector contains an unsupported predicate",
                ));
            }
            for node in walk {
                append(node?)?;
            }
        } else {
            return Err(error(Code::InvalidArgument, "mutation target is empty"));
        }
        if targets.is_empty() {
            return Err(error(
                Code::ZeroMatches,
                "mutation selector matched no element",
            ));
        }
        litchi_core::private::sort_by_key(&mut targets, |(notes, slide, _)| (*notes, *slide));
        values.include_paragraph_mark = include_paragraph_mark;
        let properties = values.properties();
        let mut groups: Vec<(usize, Vec<TextAssignment<'_>>)> = Vec::new();
        let mut notes_groups: Vec<(usize, Vec<TextAssignment<'_>>)> = Vec::new();
        for (notes, slide, target) in &targets {
            let groups = if *notes {
                &mut notes_groups
            } else {
                &mut groups
            };
            if groups.last().is_none_or(|(current, _)| current != slide) {
                groups.try_reserve(1).map_err(allocation)?;
                groups.push((*slide, Vec::new()));
            }
            let Some((_, edits)) = groups.last_mut() else {
                unreachable!("a group was just pushed")
            };
            edits.try_reserve(1).map_err(allocation)?;
            edits.push(TextAssignment::new(*target, properties));
        }
        self.commit_story_text_edits(&groups, &notes_groups, limits)
            .map_err(|err| {
                let crate::error::Source::Pptx(litchi_pptx::Error::Refused(refusal)) = err.leaf()
                else {
                    return err;
                };
                let axis = match refusal.operation() {
                    "merge_table_rows" => 1,
                    "merge_table_columns" => 0,
                    // A refused opacity, bevel or picture names its key.
                    refused => {
                        let key = props.iter().map(|(key, _)| key.as_str()).find(|key| {
                            CELL_WRITE_TABLE
                                .lookup(key)
                                .is_some_and(|(_, entry)| entry.spec.name == refused)
                        });
                        return match key {
                            Some(key) => err.with_property_wire(key),
                            None => err,
                        };
                    },
                };
                // Report the caller's span key, including the neighbour-count spelling.
                let axis = if values.span[axis].is_some() {
                    axis
                } else {
                    1 - axis
                };
                for (key, _) in props.iter() {
                    if let Some((_, entry)) = CELL_WRITE_TABLE.lookup(key.as_str())
                        && let crate::registry::Access::Set(TextSetter::Span(i)) = entry.access
                        && usize::from(i % 2) == axis
                    {
                        return error(err.code(), refusal.reason())
                            .with_property_wire(key.as_str());
                    }
                }
                err
            })
    }

    /// Publish slide-grouped text edits through one native edit.
    pub(super) fn commit_text_edits(
        &self,
        groups: &[(usize, Vec<TextAssignment<'_>>)],
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.commit_story_text_edits(groups, &[], limits)
    }

    /// Whether one of the edits adds or removes an image part.
    fn edits_images(&self, groups: &[(usize, Vec<TextAssignment<'_>>)]) -> Result<bool> {
        for (slide, edits) in groups {
            if edits.iter().any(TextAssignment::has_picture) {
                return Ok(true);
            }
            if !edits.iter().any(TextAssignment::paints) {
                continue;
            }
            let Some(scene) = self.slide_scene(*slide)? else {
                continue;
            };
            let mut shapes: Vec<usize> = edits
                .iter()
                .filter(|edit| edit.paints())
                .filter_map(|edit| match edit.target() {
                    TextTarget::Shape { shape }
                    | TextTarget::Cell { shape, .. }
                    | TextTarget::CellMerge { shape, .. } => Some(shape.get()),
                    _ => None,
                })
                .collect();
            shapes.dedup();
            for shape in shapes {
                let Ok(Some(shape)) = scene.shape(Position::new(shape)) else {
                    continue;
                };
                let xml = shape.view().xml().map_err(super::native_error)?;
                if holds_image(xml) {
                    return Ok(true);
                }
            }
        }
        Ok(false)
    }

    /// Publish slide-grouped text edits and notes-page text edits through
    /// one native edit. Notes pages are edited on the eager package: a
    /// source-backed presentation with notes edits is materialized first,
    /// as a notes text write is.
    pub(super) fn commit_story_text_edits(
        &self,
        groups: &[(usize, Vec<TextAssignment<'_>>)],
        notes: &[(usize, Vec<TextAssignment<'_>>)],
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let capacity = litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS;
        let source = self.editable_owner_for_write()?;
        let native_limit = super::native_snapshot_budget(limits);
        let mut operations = 0;
        let materialized = match (&source, notes.is_empty()) {
            (Editable::Source(package), no_notes) if !no_notes || self.edits_images(groups)? => {
                let bytes = package.to_bytes()?;
                Some(super::super::eager_package_from_source(
                    bytes,
                    self.0.ooxml_limits,
                )?)
            },
            _ => None,
        };
        let owner = match &materialized {
            Some(package) => Editable::Eager(Arc::clone(package)),
            None => source.clone(),
        };
        let (target, proof, changed) = match &owner {
            Editable::Source(package) => {
                let mut edit = package
                    .edit_with_options(super::source_edit_options(native_limit))
                    .map_err(super::native_error)?;
                for (slide, edits) in groups {
                    let chunks: Vec<&[TextAssignment<'_>]> = edits.chunks(capacity).collect();
                    operations += edit.set_text_property_chunks(Position::new(*slide), &chunks)?;
                }
                let (target, patch) = edit.commit()?.into_parts();
                let changed = !patch.is_noop();
                (Editable::Source(target), Proof::Source(patch), changed)
            },
            Editable::Eager(package) => {
                let mut edit = package
                    .edit_with_options(super::opened_edit_options(native_limit))
                    .map_err(super::native_error)?;
                for (slide, edits) in groups {
                    let chunks: Vec<&[TextAssignment<'_>]> = edits.chunks(capacity).collect();
                    operations += edit.set_text_property_chunks(*slide, &chunks)?;
                }
                for (slide, edits) in notes {
                    // One pass over the notes part.
                    let chunks: Vec<&[TextAssignment<'_>]> = edits.chunks(capacity).collect();
                    operations += edit.set_notes_text_property_chunks(*slide, &chunks)?;
                }
                let (target, patch) = edit.commit()?.into_parts();
                let changed = !patch.is_noop();
                (
                    Editable::Eager(Arc::new(target)),
                    Proof::Eager(patch),
                    changed,
                )
            },
        };
        // Native text chunks may report zero physical changes for an equal
        // assignment, but the unified setter still authored one command.
        operations = operations.max(1);
        let after = if changed {
            match &target {
                Editable::Source(package) => self.adopt_source(package.clone())?,
                Editable::Eager(package) => self.adopt_eager(Arc::clone(package)),
            }
        } else {
            self.clone()
        };
        Ok(Commit::new(after, source, target, proof, operations))
    }
}
