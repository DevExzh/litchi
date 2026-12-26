//! Rich formatting of existing `DrawingML` text bodies and table cells.
//!
//! The edits address a shape by its positional scene index and descend into
//! its text body (`p:txBody`) or, for a table frame, into one `a:tc` cell.
//! Paragraph and run positions count the direct `a:p` children of the body
//! and the `a:r`/`a:br`/`a:fld` children of a paragraph, in document order,
//! exactly as the text-body reader numbers them.
//!
//! A shape target can also replace its fill and preset geometry, which live
//! in the shape's `p:spPr` rather than its text body.
//!
//! Every rewrite is a byte splice: untouched siblings, attributes, extension
//! lists and unknown children keep their exact source bytes. Inserted
//! children follow the schema order of `a:rPr`, `a:pPr`, `a:tcPr` and
//! `p:spPr` and use the `DrawingML` prefix of the element that receives them.

use std::ops::Range;

use litchi_core::Position;
use litchi_drawingml::geom::Preset;
use litchi_drawingml::geometry::{Guide, writer::preset_adjustments};
use litchi_drawingml::text::{Alignment, Anchor, Strike, Underline};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::Reader;
use quick_xml::events::Event;
use quick_xml::name::NamespaceResolver;

use super::expanded;
use crate::table::{CellBorder, CellEdge};
use crate::{Error, Result};

#[path = "property_guard.rs"]
pub(crate) mod guard;

#[path = "property_compare.rs"]
mod property_compare;
use property_compare::same_property_element;

#[path = "drawing_format.rs"]
mod drawing_format;
pub use drawing_format::DrawingFormat;
#[path = "shape_style.rs"]
mod shape_style;
pub use shape_style::{LinearGradient, ShapeStyle};
#[path = "body_format.rs"]
mod body_format;
#[path = "cell_style.rs"]
mod cell_style;
#[path = "glyph_format.rs"]
mod glyph_format;
pub use cell_style::CellStyle;
#[path = "picture_fill.rs"]
mod picture_fill;
pub use picture_fill::{FillImage, PictureFill, RelativeRect};
#[path = "shape_3d.rs"]
pub mod shape_3d;
pub use body_format::TextFrameFormat;
pub use glyph_format::{GlyphFormat, GlyphOutline};
pub(super) mod advance;
pub(super) mod background;
mod background_attributes;
#[path = "character_format.rs"]
mod character_format;
pub(super) mod grouping;
pub(super) mod inheritance;
#[path = "paragraph_format.rs"]
mod paragraph_format;
mod table_edges;
pub use character_format::CharacterFormat;
pub use paragraph_format::{ListStyle, ParagraphFormat};

/// The largest accepted font size, in hundredths of a point (`ST_TextFontSize`).
pub const MAX_FONT_SIZE: u32 = 400_000;
/// The smallest accepted font size, in hundredths of a point (`ST_TextFontSize`).
pub const MIN_FONT_SIZE: u32 = 100;
/// The largest accepted typeface name, in bytes.
pub const MAX_TYPEFACE_BYTES: usize = 1_024;

/// The text element a [`TextAssignment`] changes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum TextTarget {
    /// Every paragraph and run of a shape's text body.
    Shape {
        /// Positional scene index of the shape.
        shape: Position,
    },
    /// One paragraph of a shape's text body.
    Paragraph {
        /// Positional scene index of the shape.
        shape: Position,
        /// Position among the body's `a:p` children.
        paragraph: Position,
    },
    /// One run (`a:r`, `a:br` or `a:fld`) of a paragraph.
    Run {
        /// Positional scene index of the shape.
        shape: Position,
        /// Position among the body's `a:p` children.
        paragraph: Position,
        /// Position among the paragraph's run children.
        run: Position,
    },
    /// Bytes `start..end` of the text of one text run (`a:r`): the run is
    /// split so that the span is a run of its own, each part carrying a copy
    /// of the run's `a:rPr`. The edit's text replaces the span and its run
    /// properties apply to that run only. The span is non-empty and lies on
    /// character boundaries of the run's text.
    RunSpan {
        /// Positional scene index of the shape.
        shape: Position,
        /// Position among the body's `a:p` children.
        paragraph: Position,
        /// Position among the paragraph's run children.
        run: Position,
        /// First byte of the span in the run's text.
        start: usize,
        /// End byte of the span in the run's text.
        end: usize,
    },
    /// One cell of a table graphic frame.
    Cell {
        /// Positional scene index of the table frame.
        shape: Position,
        /// Position among the table's `a:tr` rows.
        row: Position,
        /// Position among the row's `a:tc` cells.
        column: Position,
    },
    /// Merge a rectangle and format its anchor. Covered cells retain their
    /// original text and formatting. Both counts include the anchor.
    CellMerge {
        /// Positional scene index of the table frame.
        shape: Position,
        /// First row.
        row: Position,
        /// First column.
        column: Position,
        /// Number of columns to merge.
        columns: u16,
        /// Number of rows to merge.
        rows: u16,
    },
    /// One paragraph of a table cell's text body, as [`Self::Paragraph`]
    /// is one of a shape's.
    CellParagraph {
        /// Positional scene index of the table frame.
        shape: Position,
        /// Position among the table's `a:tr` rows.
        row: Position,
        /// Position among the row's `a:tc` cells.
        column: Position,
        /// Position among the cell body's `a:p` children.
        paragraph: Position,
    },
    /// One run (`a:r`, `a:br` or `a:fld`) of a paragraph of a table cell's
    /// text body, as [`Self::Run`] is one of a shape's.
    CellRun {
        /// Positional scene index of the table frame.
        shape: Position,
        /// Position among the table's `a:tr` rows.
        row: Position,
        /// Position among the row's `a:tc` cells.
        column: Position,
        /// Position among the cell body's `a:p` children.
        paragraph: Position,
        /// Position among the paragraph's run children.
        run: Position,
    },
    /// Bytes `start..end` of the text of one text run of a table cell,
    /// split out as [`Self::RunSpan`] splits a shape's run.
    CellRunSpan {
        /// Positional scene index of the table frame.
        shape: Position,
        /// Position among the table's `a:tr` rows.
        row: Position,
        /// Position among the row's `a:tc` cells.
        column: Position,
        /// Position among the cell body's `a:p` children.
        paragraph: Position,
        /// Position among the paragraph's run children.
        run: Position,
        /// First byte of the span in the run's text.
        start: usize,
        /// End byte of the span in the run's text.
        end: usize,
    },
}

/// An RGB colour written as `a:srgbClr@val`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Rgb(pub [u8; 3]);

/// A table cell's local fill, the fill choice of its `a:tcPr`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum CellFill {
    /// A solid RGB colour (`a:solidFill/a:srgbClr`).
    Rgb(Rgb),
    /// A solid RGB colour with an opacity byte.
    Rgba(Rgb, u8),
    /// A two-stop scaled linear gradient with a clockwise angle in degrees.
    Linear([litchi_drawingml::chart::edit::formatting::Color; 2], u16),
    /// A solid theme colour (`a:solidFill/a:schemeClr`).
    Scheme(litchi_drawingml::color::Scheme),
    /// No fill (`a:noFill`).
    None,
}

/// One cell inset of `a:tcPr`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum CellMargin {
    /// `marL`.
    Left,
    /// `marR`.
    Right,
    /// `marT`.
    Top,
    /// `marB`.
    Bottom,
}

impl CellMargin {
    /// Every inset, in `marL`, `marR`, `marT`, `marB` order.
    pub const ALL: [Self; 4] = [Self::Left, Self::Right, Self::Top, Self::Bottom];

    const fn attribute(self) -> &'static [u8] {
        match self {
            Self::Left => b"marL",
            Self::Right => b"marR",
            Self::Top => b"marT",
            Self::Bottom => b"marB",
        }
    }
}

/// A shape's own fill, the fill choice of its `p:spPr`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ShapeFill {
    /// A solid colour (`a:solidFill/a:srgbClr`).
    Solid(Rgb),
    /// RGB colour and opacity byte.
    Rgba(Rgb, u8),
    /// No fill (`a:noFill`).
    None,
}

/// Optional property assignments for one [`TextAssignment`].
///
/// Each field is `None` to leave the property as it is, `Some(None)` to
/// remove the local property, and `Some(Some(value))` to set it.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct TextProperties<'a> {
    strict: bool,
    // Shape-wide formatting keeps the existing attribute order.
    broadcast: bool,
    include_paragraph_mark: bool,
    // Set during staging on run text in a body whose runs the same batch
    // splits: the replacement must not discard markup a split would refuse.
    keep_markup: bool,
    kind_position: bool,
    text: Option<&'a str>,
    bold: Option<Option<bool>>,
    italic: Option<Option<bool>>,
    size: Option<Option<u32>>,
    color: Option<Option<Rgb>>,
    font: Option<Option<&'a str>>,
    latin: Option<Option<&'a str>>,
    character: CharacterFormat<'a>,
    paragraph: ParagraphFormat,
    tabs: Option<&'a [(i32, litchi_drawingml::text::TabAlignment)]>,
    paragraph_language: Option<Option<&'a str>>,
    frame: TextFrameFormat,
    drawing: DrawingFormat,
    style: Option<&'a ShapeStyle>,
    align: Option<Option<Alignment>>,
    underline: Option<Option<Underline>>,
    strike: Option<Option<Strike>>,
    fill: Option<Option<CellFill>>,
    anchor: Option<Option<Anchor>>,
    margins: [Option<Option<i64>>; 4],
    borders: &'a [(CellEdge, Option<CellBorder>)],
    shape_fill: Option<Option<ShapeFill>>,
    geometry: Option<Preset>,
    adjustments: Option<&'a [Guide]>,
    // Few edits assign these, and a batch keeps one value for each target.
    picture: Option<&'a PictureFill>,
    cell_style: Option<&'a CellStyle>,
}

impl<'a> TextProperties<'a> {
    /// Replace the target's text. A run keeps its run properties; a
    /// paragraph, shape or cell keeps its first paragraph's properties and
    /// first run's properties. A line feed starts a line break inside a
    /// paragraph and a new paragraph inside a shape or cell; unlike
    /// [`super::Edit::set_shape_texts`], a shape whose body holds no run
    /// (an empty placeholder) is accepted.
    #[must_use]
    pub const fn with_text(mut self, text: &'a str) -> Self {
        self.text = Some(text);
        self
    }
    /// Refuse a run's replacement text when the run holds markup other
    /// than its properties and plain text, such as a comment or a nested
    /// element, which the replacement would discard. Search with
    /// formatting replaces the text of the runs it matches this way.
    #[must_use]
    pub const fn with_plain_run_markup(mut self) -> Self {
        self.keep_markup = true;
        self
    }
    /// Admit a run or run-span target whose position the caller chose
    /// among the paragraph's children of the target's own kind, such as a
    /// text run among text runs.
    ///
    /// This does not convert positions: the target's `run` position is
    /// still the physical position among every run-like child (`a:r`,
    /// `a:br`, `a:fld`), as without this flag. The flag only changes how
    /// run-like children bound to DrawingML through a character reference
    /// are treated: with it, they count at their physical position like any
    /// other run-like child; without it, one before the target refuses the
    /// edit. In a paragraph holding a line break, a field and then the text
    /// runs `One` and `Two`, `One` is run position 2 with or without the
    /// flag, whichever of them is bound that way. The flag has no effect on
    /// other targets.
    #[must_use]
    pub const fn with_kind_position(mut self) -> Self {
        self.kind_position = true;
        self
    }
    /// Set or remove `a:rPr@b` on every addressed run.
    #[must_use]
    pub const fn with_bold(mut self, value: Option<bool>) -> Self {
        self.bold = Some(value);
        self
    }
    /// Set or remove `a:rPr@i` on every addressed run.
    #[must_use]
    pub const fn with_italic(mut self, value: Option<bool>) -> Self {
        self.italic = Some(value);
        self
    }
    /// Set or remove `a:rPr@sz`, in hundredths of a point.
    #[must_use]
    pub const fn with_size(mut self, value: Option<u32>) -> Self {
        self.size = Some(value);
        self
    }
    /// Set or remove the run's solid text fill.
    #[must_use]
    pub const fn with_color(mut self, value: Option<Rgb>) -> Self {
        self.color = Some(value);
        self
    }
    /// Set or remove the latin, east-Asian and complex-script typefaces together.
    #[must_use]
    pub const fn with_font(mut self, value: Option<&'a str>) -> Self {
        self.font = Some(value);
        self
    }
    /// Set or remove only the latin typeface (`a:latin`).
    #[must_use]
    pub const fn with_latin(mut self, value: Option<&'a str>) -> Self {
        self.latin = Some(value);
        self
    }

    /// Apply local character formatting, including script-specific typefaces.
    #[must_use]
    pub const fn with_character_format(mut self, value: CharacterFormat<'a>) -> Self {
        self.character = value;
        self
    }
    /// Apply transform, outline or picture crop assignments to a drawing.
    #[must_use]
    pub const fn with_drawing_format(mut self, format: DrawingFormat) -> Self {
        self.drawing = format;
        self
    }
    /// Apply local text frame settings. A cell accepts its anchor, orientation and insets.
    #[must_use]
    pub const fn with_text_frame(mut self, value: TextFrameFormat) -> Self {
        self.frame = value;
        self
    }
    /// Set or remove `a:rPr@u` on every addressed run.
    #[must_use]
    pub const fn with_underline(mut self, value: Option<Underline>) -> Self {
        self.underline = Some(value);
        self
    }
    /// Set or remove `a:rPr@strike` on every addressed run.
    #[must_use]
    pub const fn with_strike(mut self, value: Option<Strike>) -> Self {
        self.strike = Some(value);
        self
    }
    /// Set or remove a table cell's local fill (`a:tcPr`): a solid RGB or
    /// theme colour, or no fill; cells only.
    #[must_use]
    pub const fn with_fill(mut self, value: Option<CellFill>) -> Self {
        self.fill = Some(value);
        self
    }
    /// Assign cell borders. A missing value removes the local edge override.
    /// Each edge may be assigned once per cell edit.
    #[must_use]
    pub const fn with_cell_borders(
        mut self,
        borders: &'a [(CellEdge, Option<CellBorder>)],
    ) -> Self {
        self.borders = borders;
        self
    }
    /// Set or remove a table cell's vertical anchor (`a:tcPr@anchor`);
    /// cells only.
    #[must_use]
    pub const fn with_cell_anchor(mut self, value: Option<Anchor>) -> Self {
        self.anchor = Some(value);
        self
    }
    /// Set or remove one table cell inset (`a:tcPr@marL`, …), in EMU; cells
    /// only.
    #[must_use]
    pub const fn with_cell_margin(mut self, margin: CellMargin, value: Option<i64>) -> Self {
        self.margins[margin as usize] = Some(value);
        self
    }
    /// Set or remove a shape's own fill (`p:spPr`); shape targets only.
    /// Removal deletes the local fill choice, so the shape inherits its fill
    /// from its style or placeholder.
    #[must_use]
    pub const fn with_shape_fill(mut self, value: Option<ShapeFill>) -> Self {
        self.shape_fill = Some(value);
        self
    }
    /// Replace a shape's geometry with a preset (`a:prstGeom`, with no
    /// adjust values); shape targets only. Assigning the shape's current
    /// preset keeps its adjust values and changes nothing.
    #[must_use]
    pub const fn with_geometry(mut self, value: Preset) -> Self {
        self.geometry = Some(value);
        self
    }
    /// Replace the adjustment guides of the assigned or existing preset.
    #[must_use]
    pub const fn with_adjustments(mut self, guides: &'a [Guide]) -> Self {
        self.adjustments = Some(guides);
        self
    }
    /// Change the opacity and bevel of a table cell.
    #[must_use]
    pub const fn with_cell_style(mut self, style: &'a CellStyle) -> Self {
        self.cell_style = Some(style);
        self
    }
    /// Change the picture fill of a shape or table cell. Adding or removing
    /// a picture needs an edit of an opened package, which owns the image
    /// parts.
    #[must_use]
    pub const fn with_picture_fill(mut self, fill: &'a PictureFill) -> Self {
        self.picture = Some(fill);
        self
    }
    /// The replacement text, if any.
    #[must_use]
    pub const fn text(&self) -> Option<&'a str> {
        self.text
    }
    fn has_run_properties(&self) -> bool {
        self.character != CharacterFormat::default()
            || self.bold.is_some()
            || self.italic.is_some()
            || self.size.is_some()
            || self.color.is_some()
            || self.font.is_some()
            || self.latin.is_some()
            || self.underline.is_some()
            || self.strike.is_some()
    }
    fn has_shape_properties(&self) -> bool {
        self.style.is_some()
            || self.shape_fill.is_some()
            || self.geometry.is_some()
            || self.adjustments.is_some()
            || self.drawing != DrawingFormat::default()
    }
    fn validate_drawing_target(&self, shape: crate::shape::Shape<'_>) -> Result<()> {
        use crate::shape::Shape;
        if self.has_body_properties() && !matches!(shape, Shape::Auto(_) | Shape::Table(_)) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "set_text_properties",
                "the selected drawing kind has no editable text body",
            ));
        }
        if !self.has_shape_properties() {
            return self.validate_picture_target(shape);
        }
        let supported = match shape {
            Shape::Auto(_) => !self.drawing.has_picture_properties(),
            Shape::Picture(_) => self.shape_fill.is_none() && self.adjustments.is_none(),
            Shape::Connector(_) | Shape::Group(_) => {
                self.geometry.is_none_or(|preset| {
                    matches!(shape, Shape::Connector(_))
                        && super::transaction::connector_preset(preset)
                }) && self.shape_fill.is_none()
                    && !self.drawing.has_picture_properties()
                    && (!matches!(shape, Shape::Group(_))
                        || (!self.drawing.has_line() && self.adjustments.is_none()))
            },
            _ => false,
        };
        let styled = self.style.is_none_or(|style| {
            matches!(shape, Shape::Auto(_))
                || (matches!(shape, Shape::Picture(_)) && style.is_picture_effect())
        });
        if supported && styled {
            self.validate_picture_target(shape)
        } else {
            Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "set_text_properties",
                "the selected drawing kind does not support these drawing properties",
            ))
        }
    }

    fn validate_picture_target(&self, shape: crate::shape::Shape<'_>) -> Result<()> {
        use crate::shape::Shape;
        if self.picture.is_some() && !matches!(shape, Shape::Auto(_) | Shape::Table(_)) {
            return Err(shape_style::unsupported(
                "image",
                "the selected drawing kind has no picture fill",
            ));
        }
        Ok(())
    }

    fn has_paragraph_properties(&self) -> bool {
        self.align.is_some()
            || self.paragraph != ParagraphFormat::default()
            || self.tabs.is_some()
            || self.paragraph_language.is_some()
    }
    fn has_body_properties(&self) -> bool {
        self.text.is_some()
            || self.has_run_properties()
            || self.has_paragraph_properties()
            || self.frame != TextFrameFormat::default()
    }
    /// Whether a cell-only property (fill, anchor, insets) is assigned.
    fn has_cell_properties(&self) -> bool {
        self.fill.is_some()
            || self.anchor.is_some()
            || self.margins.iter().any(Option::is_some)
            || !self.borders.is_empty()
            || self.cell_style.is_some()
    }
    fn is_empty(&self) -> bool {
        !self.has_body_properties()
            && !self.has_cell_properties()
            && !self.has_shape_properties()
            && self.picture.is_none()
    }
}

/// One formatting assignment for [`super::Edit::set_text_properties`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TextAssignment<'a> {
    table_edges: table_edges::Edges<'a>,
    target: TextTarget,
    properties: TextProperties<'a>,
}

// A batch keeps one assignment for each target, thousands for a large table.
// Hold what few edits assign by reference.
const _: () = assert!(size_of::<TextAssignment<'_>>() <= 768);

impl<'a> TextAssignment<'a> {
    /// Assign `properties` to `target`.
    #[must_use]
    pub const fn new(target: TextTarget, properties: TextProperties<'a>) -> Self {
        Self {
            target,
            properties,
            table_edges: table_edges::Edges::Cell,
        }
    }
    /// Whether the edit assigns a picture fill.
    #[must_use]
    pub const fn has_picture(&self) -> bool {
        self.properties.picture.is_some()
    }
    /// The image the edit fills its target with.
    pub(super) fn picture_image(&self) -> Option<&'a [u8]> {
        match &self.properties.picture?.image {
            Some(FillImage::Set(data)) => Some(data),
            _ => None,
        }
    }
    /// Whether the edit assigns a fill that takes the place of a picture.
    #[must_use]
    pub fn paints(&self) -> bool {
        let style = self.properties.style;
        self.properties.shape_fill.is_some()
            || self.properties.fill.is_some()
            || style.is_some_and(|style| {
                style.gradient.as_ref().is_some_and(Option::is_some)
                    || style.pattern.as_ref().is_some_and(Option::is_some)
            })
    }
    /// The picture fill of the edit with the relationship of its image.
    /// Another fill removes the picture.
    pub(super) fn resolved_picture(&self, relationship: Option<&str>) -> Option<PictureFill> {
        if let Some(picture) = self.properties.picture {
            return Some(PictureFill {
                relationship: relationship.map(str::to_owned),
                ..picture.clone()
            });
        }
        self.paints().then(|| PictureFill {
            image: Some(FillImage::Remove),
            ..PictureFill::default()
        })
    }
    /// The same edit with another picture fill.
    pub(super) fn with_resolved_picture<'b>(
        &self,
        picture: Option<&'b PictureFill>,
    ) -> TextAssignment<'b>
    where
        'a: 'b,
    {
        let mut edit: TextAssignment<'b> = *self;
        edit.properties.picture = picture;
        edit
    }
    /// The addressed element.
    #[must_use]
    pub const fn target(&self) -> TextTarget {
        self.target
    }
    /// The assignments.
    #[must_use]
    pub const fn properties(&self) -> &TextProperties<'a> {
        &self.properties
    }
}

pub(crate) fn stage_text_properties_with_limits(
    xml: &[u8],
    edits: &[TextAssignment<'_>],
    max_text_bytes: usize,
    max_output_bytes: usize,
    shape_limits: crate::shape::Limits,
) -> Result<(Option<Vec<u8>>, usize)> {
    if edits.is_empty() {
        return Ok((None, 0));
    }
    if edits.len() > super::MAX_SHAPE_PROPERTIES_REPLACEMENTS {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::ShapeProperties),
            observed: edits.len(),
            maximum: super::MAX_SHAPE_PROPERTIES_REPLACEMENTS,
        });
    }
    let mut text_bytes = 0usize;
    for edit in edits {
        validate(edit)?;
        validate_replacement(edit)?;
        text_bytes = text_bytes
            .checked_add(edit.properties.text.map_or(0, str::len))
            .ok_or(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
                observed: usize::MAX,
                maximum: max_text_bytes,
            })?;
    }
    if text_bytes > max_text_bytes {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
            observed: text_bytes,
            maximum: max_text_bytes,
        });
    }
    let edits: Vec<_> = edits.iter().collect();
    stage_admitted_text_edits(xml, &edits, max_output_bytes, None, shape_limits)
}

/// Stage several already bounded batches of text formatting edits, applied
/// in order, in one scene read and one read-back. Each chunk keeps the limits
/// of [`stage_text_properties_with_limits`]; the chunk count is bounded by the
/// scene's shape limit and the total by 100,000 edits.
///
/// With `changes`, it is cleared and then receives, for each edit in order,
/// whether that edit changed the bytes of its target element as the earlier
/// edits left them, as one edit applied after the other reports it.
pub(crate) fn stage_text_property_chunks_with_limits(
    xml: &[u8],
    chunks: &[&[TextAssignment<'_>]],
    max_text_bytes: usize,
    max_output_bytes: usize,
    mut changes: Option<&mut Vec<bool>>,
    shape_limits: crate::shape::Limits,
) -> Result<(Option<Vec<u8>>, usize)> {
    if let Some(changes) = changes.as_deref_mut() {
        changes.clear();
    }
    if chunks.len() > shape_limits.shapes() {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::ShapeProperties),
            observed: chunks.len(),
            maximum: shape_limits.shapes(),
        });
    }
    let mut total = 0usize;
    for chunk in chunks {
        if chunk.len() > super::MAX_SHAPE_PROPERTIES_REPLACEMENTS {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(
                    crate::opened::CodecLimitKind::ShapeProperties,
                ),
                observed: chunk.len(),
                maximum: super::MAX_SHAPE_PROPERTIES_REPLACEMENTS,
            });
        }
        let mut text_bytes = 0usize;
        for edit in *chunk {
            validate(edit)?;
            validate_replacement(edit)?;
            text_bytes = text_bytes
                .checked_add(edit.properties.text.map_or(0, str::len))
                .ok_or(Error::Limit {
                    kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
                    observed: usize::MAX,
                    maximum: max_text_bytes,
                })?;
        }
        if text_bytes > max_text_bytes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
                observed: text_bytes,
                maximum: max_text_bytes,
            });
        }
        total = total.checked_add(chunk.len()).ok_or(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::ShapeProperties),
            observed: usize::MAX,
            maximum: 100_000,
        })?;
    }
    if total > 100_000 {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::ShapeProperties),
            observed: total,
            maximum: 100_000,
        });
    }
    if total == 0 {
        return Ok((None, 0));
    }
    // References: an assignment is large, and the caller keeps them all.
    let mut edits = Vec::new();
    edits
        .try_reserve_exact(total)
        .map_err(|source| Error::Allocation {
            resource: "opened-presentation text property chunks",
            source,
        })?;
    for chunk in chunks {
        edits.extend(*chunk);
    }
    stage_admitted_text_edits(xml, &edits, max_output_bytes, changes, shape_limits)
}

/// The staging of admitted text formatting edits: one scene read, the
/// edited elements rewritten in order, one splice and one read-back.
///
/// With `changes`, each edit's change (its element's bytes differ after it)
/// is appended in order.
fn stage_admitted_text_edits(
    xml: &[u8],
    edits: &[&TextAssignment<'_>],
    max_output_bytes: usize,
    mut changes: Option<&mut Vec<bool>>,
    shape_limits: crate::shape::Limits,
) -> Result<(Option<Vec<u8>>, usize)> {
    if edits.iter().any(|edit| {
        let properties = &edit.properties;
        properties.text.is_some()
            || properties.has_run_properties()
            || properties.has_paragraph_properties()
    }) {
        expanded::refuse_unwritten_namespace_forms(xml, "set_text_properties")?;
    }
    if let Some(changes) = changes.as_deref_mut() {
        changes
            .try_reserve_exact(edits.len())
            .map_err(|source| Error::Allocation {
                resource: "opened-presentation text property changes",
                source,
            })?;
    }
    // Marks the current edit (the last entry) changed.
    let mark = |changes: &mut Option<&mut Vec<bool>>| {
        if let Some(last) = changes
            .as_deref_mut()
            .and_then(|changes| changes.last_mut())
        {
            *last = true;
        }
    };
    let original = crate::shape::Scene::read(xml, shape_limits)?;
    if original.is_rewritten() {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "set_text_properties",
            "text property edits do not support markup-compatibility branch selection",
        ));
    }
    // Every target is a leaf element of the original scene (a text shape or
    // a table frame), so their spans are disjoint: each edit rewrites its
    // shape's current element, and the rewritten elements are spliced into
    // the part once. This keeps a batch proportional to the part plus the
    // edited elements, rather than reading the scene again for every edit.
    let mut elements: Vec<(usize, Range<usize>, Vec<u8>)> = Vec::new();
    let mut slots: std::collections::HashMap<usize, usize> = std::collections::HashMap::new();
    // A table frame's cells, located once and rewritten in place, so a
    // batch of cell edits is proportional to the table plus the edited
    // cells rather than reparsing the frame per edit.
    let mut tables: std::collections::HashMap<usize, TableCells> = std::collections::HashMap::new();
    // A shape's paragraphs, located once, for paragraph and run edits that
    // touch nothing outside their paragraph: a batch of them on one body (the
    // notes page's, a long text box's) is proportional to the body plus the
    // edited paragraphs.
    let mut bodies: std::collections::HashMap<usize, ShapeParagraphs> =
        std::collections::HashMap::new();
    let strict = strict_part(xml)?;
    // Each check is made once per shape, and only when an edit needs it.
    // Formatting or replacing the text of a whole shape or cell selects no
    // text position: the rewrite reaches, or replaces, every paragraph and
    // run, however its binding reads. A shape's children are still read by
    // name, and a cell's row and column are still positions.
    let mut checked = std::collections::HashSet::new();
    let scope_at = |shape: crate::shape::Shape<'_>| {
        crate::table::shape::navigation_scope(xml, shape.common().namespace_offset())
    };
    let may_have_references = memchr::memchr(b'&', xml).is_some();
    for &edit in edits {
        let shape = original.at(shape_position(edit.target).get())?;
        edit.properties.validate_drawing_target(shape)?;
        // Local text edits check only their addressed path during lookup.
        if !may_have_references
            || matches!(
                edit.target,
                TextTarget::Paragraph { .. } | TextTarget::Run { .. } | TextTarget::RunSpan { .. }
            )
            || !edit.properties.has_body_properties()
        {
            continue;
        }
        let position = shape_position(edit.target);
        // A text position inside a cell is checked with the text positions
        // of its table; that check includes the cells.
        let selection = match edit.target {
            TextTarget::Shape { .. } => None,
            TextTarget::Cell { .. } | TextTarget::CellMerge { .. } => {
                Some(crate::namespace::positions::Selection::Cells)
            },
            _ => Some(crate::namespace::positions::Selection::Text),
        };
        let text = matches!(
            selection,
            Some(crate::namespace::positions::Selection::Text)
        );
        if checked.contains(&(position, true)) || !checked.insert((position, text)) {
            continue;
        }
        let range = shape.common().span()?.range(xml.len())?;
        match selection {
            None => {
                let scope = scope_at(shape)?;
                let fragment = &xml[range];
                shape_children(fragment, &root(fragment)?, &scope)?;
            },
            Some(selection) => {
                crate::namespace::positions::check(xml, range, selection, "set_text_properties")?;
            },
        }
    }
    // Text bodies in which this batch splits runs. Search with formatting
    // replaces the text of the matching runs, then formats the matches: the
    // replacement must keep every run's markup the split would refuse.
    let mut split_bodies = std::collections::HashSet::new();
    for &edit in edits {
        if matches!(
            edit.target,
            TextTarget::RunSpan { .. } | TextTarget::CellRunSpan { .. }
        ) && let Some(body) = run_body(edit.target)
        {
            split_bodies.insert(body);
        }
    }
    let mut changed = 0;
    let mut merge_cells = 0usize;
    for &original_edit in edits {
        let mut adjusted;
        let keep_markup = !split_bodies.is_empty()
            && original_edit.properties.text.is_some()
            && matches!(
                original_edit.target,
                TextTarget::Run { .. } | TextTarget::CellRun { .. }
            )
            && run_body(original_edit.target).is_some_and(|body| split_bodies.contains(&body));
        let edit = if strict || (keep_markup && !original_edit.properties.keep_markup) {
            adjusted = *original_edit;
            adjusted.properties.strict = strict;
            adjusted.properties.keep_markup |= keep_markup;
            &adjusted
        } else {
            original_edit
        };
        if let Some(changes) = changes.as_deref_mut() {
            changes.push(false);
        }
        let index = shape_position(edit.target).get();
        let shape = original.at(index)?;
        let slot = match slots.get(&index) {
            Some(slot) => *slot,
            None => {
                let span = shape.common().span()?.range(xml.len())?;
                elements
                    .try_reserve(1)
                    .map_err(|source| Error::Allocation {
                        resource: "opened-presentation text property elements",
                        source,
                    })?;
                slots.insert(index, elements.len());
                elements.push((index, span.clone(), xml[span].to_vec()));
                elements.len() - 1
            },
        };
        let is_table = matches!(shape, crate::shape::Shape::Table(_));
        let element = &elements[slot].2;
        let cell = match edit.target {
            TextTarget::Cell { row, column, .. }
            | TextTarget::CellMerge { row, column, .. }
            | TextTarget::CellParagraph { row, column, .. }
            | TextTarget::CellRun { row, column, .. }
            | TextTarget::CellRunSpan { row, column, .. } => Some((row.get(), column.get())),
            _ => None,
        };
        let replacement = match cell {
            Some((row, column)) => {
                if !is_table {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        "set_text_properties",
                        "a table cell edit requires a table graphic frame",
                    ));
                }
                if !tables.contains_key(&slot) {
                    let cells = TableCells::locate(xml, elements[slot].1.clone())?;
                    tables.try_reserve(1).map_err(|source| Error::Allocation {
                        resource: "opened-presentation text property tables",
                        source,
                    })?;
                    tables.insert(slot, cells);
                }
                let Some(cells) = tables.get_mut(&slot) else {
                    unreachable!("the table's cells were just located")
                };
                let merged = if let TextTarget::CellMerge { columns, rows, .. } = edit.target {
                    merge_cells =
                        merge_cells.saturating_add(usize::from(columns) * usize::from(rows));
                    if merge_cells > 100_000 {
                        return Err(Error::Limit {
                            kind: crate::opened::LimitKind::Codec(
                                crate::opened::CodecLimitKind::ShapeProperties,
                            ),
                            observed: merge_cells,
                            maximum: 100_000,
                        });
                    }
                    cells.merge(element, row, column, columns, rows)?
                } else {
                    false
                };
                let selected = cells.cell(element, row, column)?;
                let current = selected.xml;
                let inherited = selected.scope.as_ref();
                let exposed;
                let mut grid_edit;
                let edit = if edit.table_edges != table_edges::Edges::Cell {
                    exposed = cells.exposed_edges(element, row, column, edit)?;
                    if exposed.is_empty() && edit.properties.fill.is_none() {
                        continue;
                    }
                    grid_edit = *edit;
                    grid_edit.properties.borders = &exposed;
                    &grid_edit
                } else {
                    check_cell_target(current, !edit.properties.borders.is_empty())?;
                    edit
                };
                let rewritten = match edit.target {
                    TextTarget::CellParagraph { paragraph, .. } => rewrite_cell_paragraph(
                        current,
                        inherited,
                        paragraph.get(),
                        &edit.properties,
                    ),
                    TextTarget::CellRun { paragraph, run, .. } => rewrite_cell_run(
                        current,
                        inherited,
                        paragraph.get(),
                        run.get(),
                        None,
                        &edit.properties,
                    ),
                    TextTarget::CellRunSpan {
                        paragraph,
                        run,
                        start,
                        end,
                        ..
                    } => rewrite_cell_run(
                        current,
                        inherited,
                        paragraph.get(),
                        run.get(),
                        Some(start..end),
                        &edit.properties,
                    ),
                    _ => rewrite_scoped_cell(current, &edit.properties, Some(inherited)),
                }?;
                if merged
                    || rewritten.as_slice() != current
                        && (edit.properties.text.is_some()
                            || !same_property_element(current, &rewritten, Some(inherited))?)
                {
                    cells.rewritten.insert(selected.span, rewritten);
                    changed += 1;
                    mark(&mut changes);
                }
                continue;
            },
            None => {
                if is_table || edit.properties.has_cell_properties() {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        "set_text_properties",
                        "text formatting requires a shape text body; fill applies to table cells",
                    ));
                }
                let local = match edit.target {
                    TextTarget::Paragraph { paragraph, .. } => Some((paragraph.get(), None, None)),
                    TextTarget::Run { paragraph, run, .. } => {
                        Some((paragraph.get(), Some(run.get()), None))
                    },
                    TextTarget::RunSpan {
                        paragraph,
                        run,
                        start,
                        end,
                        ..
                    } => Some((paragraph.get(), Some(run.get()), Some(start..end))),
                    _ => None,
                }
                .filter(|_| {
                    edit.properties.has_body_properties() && !edit.properties.has_shape_properties()
                });
                match local {
                    Some((paragraph, run, span)) => {
                        if !bodies.contains_key(&slot) {
                            let inherited = scope_at(shape)?;
                            let located = ShapeParagraphs::locate(element, &inherited)?;
                            bodies.try_reserve(1).map_err(|source| Error::Allocation {
                                resource: "opened-presentation text property bodies",
                                source,
                            })?;
                            bodies.insert(slot, located);
                        }
                        let Some(located) = bodies.get_mut(&slot) else {
                            unreachable!("the shape's paragraphs were just located")
                        };
                        let (physical, current) = located.paragraph(element, paragraph)?;
                        if paragraph >= located.shared_prefix {
                            return Err(ambiguous_text_target(&edit.properties));
                        }
                        // A whole-run edit compared its run already.
                        let compared = run.is_some() && span.is_none();
                        let rewritten = rewrite_scoped_paragraph(
                            current,
                            run,
                            span,
                            &edit.properties,
                            Some(&located.scope),
                        )?;
                        if rewritten.as_slice() != current
                            && (edit.properties.text.is_some()
                                || compared
                                || !same_property_element(
                                    current,
                                    &rewritten,
                                    Some(&located.scope),
                                )?)
                        {
                            located.rewritten.insert(physical, rewritten);
                            changed += 1;
                            mark(&mut changes);
                        }
                        continue;
                    },
                    None => {
                        // A whole-shape edit sees the paragraph edits before it.
                        if let Some(located) = bodies.remove(&slot)
                            && !located.rewritten.is_empty()
                        {
                            elements[slot].2 = located.splice(&elements[slot].2)?;
                        }
                        let scope = scope_at(shape)?;
                        rewrite_shape(&elements[slot].2, edit.target, &edit.properties, &scope)?
                    },
                }
            },
        };
        let element = &elements[slot].2;
        if replacement != *element {
            if edit.properties.text.is_none() {
                let scope = scope_at(shape)?;
                if same_property_element(element, &replacement, Some(&scope))? {
                    continue;
                }
            }
            elements[slot].2 = replacement;
            changed += 1;
            mark(&mut changes);
        }
    }
    if changed == 0 {
        return Ok((None, 0));
    }
    for (slot, cells) in tables {
        if !cells.rewritten.is_empty() {
            elements[slot].2 = cells.splice(&elements[slot].2)?;
        }
    }
    for (slot, located) in bodies {
        if !located.rewritten.is_empty() {
            elements[slot].2 = located.splice(&elements[slot].2)?;
        }
    }
    elements.sort_unstable_by_key(|(_, span, _)| span.start);
    if elements
        .windows(2)
        .any(|pair| pair[0].1.end > pair[1].1.start)
    {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "text property edits address nested shapes",
        ));
    }
    let removed: usize = elements.iter().map(|(_, span, _)| span.len()).sum();
    let added: usize = elements.iter().map(|(_, _, bytes)| bytes.len()).sum();
    let length = (xml.len() - removed)
        .checked_add(added)
        .ok_or(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed: usize::MAX,
            maximum: max_output_bytes,
        })?;
    if length > max_output_bytes {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed: length,
            maximum: max_output_bytes,
        });
    }
    let mut candidate = Vec::new();
    candidate
        .try_reserve_exact(length)
        .map_err(|source| Error::Allocation {
            resource: "opened-presentation text property output",
            source,
        })?;
    let mut cursor = 0;
    for (_, span, bytes) in &elements {
        candidate.extend_from_slice(&xml[cursor..span.start]);
        candidate.extend_from_slice(bytes);
        cursor = span.end;
    }
    candidate.extend_from_slice(&xml[cursor..]);
    if candidate == xml {
        return Ok((None, 0));
    }
    let published = crate::shape::Scene::read(&candidate, shape_limits)?;
    if published.is_rewritten() || published.len() != original.len() {
        return Err(Error::Invalid(
            "opened-presentation text property batch changed the semantic shape graph".into(),
        ));
    }
    for index in 0..original.len() {
        if original.at(index)?.id() != published.at(index)?.id() {
            return Err(Error::Invalid(
                "opened-presentation text property batch changed shape identities".into(),
            ));
        }
    }
    Ok((Some(candidate), changed))
}

const fn shape_position(target: TextTarget) -> Position {
    match target {
        TextTarget::Shape { shape }
        | TextTarget::Paragraph { shape, .. }
        | TextTarget::Run { shape, .. }
        | TextTarget::RunSpan { shape, .. }
        | TextTarget::Cell { shape, .. }
        | TextTarget::CellMerge { shape, .. }
        | TextTarget::CellParagraph { shape, .. }
        | TextTarget::CellRun { shape, .. }
        | TextTarget::CellRunSpan { shape, .. } => shape,
    }
}

/// Replacement text in existing markup discards the target's runs and moves
/// a run or paragraph template. Character, paragraph, text frame, drawing
/// and cell border formatting beyond the original properties would then be
/// applied to content whose original markup cannot be checked, so they are
/// assigned separately. New runs and paragraphs have no original markup and
/// take both at once.
fn validate_replacement(edit: &TextAssignment<'_>) -> Result<()> {
    let properties = &edit.properties;
    if properties.text.is_some()
        && (properties.character != CharacterFormat::default()
            || properties.paragraph != ParagraphFormat::default()
            || properties.tabs.is_some()
            || properties.paragraph_language.is_some()
            || properties.frame != TextFrameFormat::default()
            || properties.style.is_some()
            || properties.drawing != DrawingFormat::default()
            || !properties.borders.is_empty())
    {
        return Err(unsupported_property(
            "replacement text cannot be combined with character, paragraph, text frame, \
             drawing or cell border formatting; assign the text and the formatting separately",
        ));
    }
    Ok(())
}

/// The text body a run or run-span target edits: its shape and, in a
/// table, its cell.
fn run_body(target: TextTarget) -> Option<(usize, Option<(usize, usize)>)> {
    match target {
        TextTarget::Run { shape, .. } | TextTarget::RunSpan { shape, .. } => {
            Some((shape.get(), None))
        },
        TextTarget::CellRun {
            shape, row, column, ..
        }
        | TextTarget::CellRunSpan {
            shape, row, column, ..
        } => Some((shape.get(), Some((row.get(), column.get())))),
        _ => None,
    }
}

fn validate(edit: &TextAssignment<'_>) -> Result<()> {
    let properties = &edit.properties;
    properties.drawing.validate()?;
    properties.validate_paint()?;
    if properties.keep_markup
        && !matches!(
            edit.target,
            TextTarget::Run { .. }
                | TextTarget::RunSpan { .. }
                | TextTarget::CellRun { .. }
                | TextTarget::CellRunSpan { .. }
        )
    {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "the plain run markup check applies to run and run span targets",
        ));
    }
    if matches!(
        edit.target,
        TextTarget::Cell { .. } | TextTarget::CellMerge { .. }
    ) {
        let frame = &properties.frame;
        if frame.columns.is_some()
            || frame.autofit.is_some()
            || frame.font_scale.is_some()
            || frame.line_reduction.is_some()
        {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "set_text_properties",
                "table cells accept only anchor, orientation, wrapping and insets from the text frame",
            ));
        }
        if frame
            .insets
            .flatten()
            .is_some_and(|insets| insets.into_iter().any(|n| n < 0))
        {
            return Err(invalid_property_value("cell insets cannot be negative"));
        }
        if (frame.anchor.is_some() && properties.anchor.is_some())
            || (frame.insets.is_some() && properties.margins.iter().any(Option::is_some))
        {
            return Err(invalid_property_value(
                "cell insets or anchor were assigned twice",
            ));
        }
    }
    properties.frame.validate()?;
    if properties.frame != TextFrameFormat::default()
        && !matches!(
            edit.target,
            TextTarget::Shape { .. } | TextTarget::Cell { .. } | TextTarget::CellMerge { .. }
        )
    {
        return Err(unsupported_property(
            "text frame settings require a shape or cell",
        ));
    }
    properties.character.validate()?;
    properties.validate_paragraph()?;
    if properties.has_paragraph_properties()
        && matches!(
            edit.target,
            TextTarget::Run { .. }
                | TextTarget::CellRun { .. }
                | TextTarget::RunSpan { .. }
                | TextTarget::CellRunSpan { .. }
        )
    {
        return Err(unsupported_property(
            "paragraph properties cannot be assigned to an individual run",
        ));
    }
    if properties.is_empty()
        && !matches!(edit.table_edges, table_edges::Edges::Grid(_))
        && !matches!(edit.target, TextTarget::CellMerge { .. })
    {
        return Err(Error::Invalid(
            "a text property edit assigns nothing".into(),
        ));
    }
    if let Some(Some(size)) = properties.size
        && !(MIN_FONT_SIZE..=MAX_FONT_SIZE).contains(&size)
    {
        return Err(invalid_property_value(
            "font size must be between 1 and 4000 points",
        ));
    }
    for face in [properties.font, properties.latin]
        .into_iter()
        .flatten()
        .flatten()
    {
        if face.is_empty() || face.len() > MAX_TYPEFACE_BYTES {
            return Err(invalid_property_value(
                "a typeface name must have 1 to 1024 bytes",
            ));
        }
        check_characters(face)?;
    }
    if let Some(text) = properties.text {
        check_characters(text)?;
        if matches!(
            edit.target,
            TextTarget::Run { .. }
                | TextTarget::RunSpan { .. }
                | TextTarget::CellRun { .. }
                | TextTarget::CellRunSpan { .. }
        ) && text.contains(['\n', '\r'])
        {
            return Err(Error::Invalid(
                "run text cannot contain a line break".into(),
            ));
        }
    }
    if let TextTarget::RunSpan { start, end, .. } | TextTarget::CellRunSpan { start, end, .. } =
        edit.target
        && start >= end
    {
        return Err(Error::Invalid("a run span is empty".into()));
    }
    if properties.has_cell_properties()
        && !matches!(
            edit.target,
            TextTarget::Cell { .. } | TextTarget::CellMerge { .. }
        )
    {
        return Err(unsupported_property(
            "cell properties require a cell target",
        ));
    }
    if properties.picture.is_some()
        && !matches!(
            edit.target,
            TextTarget::Shape { .. } | TextTarget::Cell { .. } | TextTarget::CellMerge { .. }
        )
    {
        return Err(shape_style::unsupported(
            "image",
            "a picture fill requires a shape or table cell",
        ));
    }
    let mut seen_edges = [false; 6];
    for &(edge, border) in properties.borders {
        if std::mem::replace(&mut seen_edges[edge as usize], true) {
            return Err(invalid_property_value(
                "a table cell border was assigned twice",
            ));
        }
        if border.is_some_and(CellBorder::too_wide) {
            return Err(invalid_property_value(
                "the cell border width exceeds the DrawingML range",
            ));
        }
    }
    for margin in properties.margins.into_iter().flatten().flatten() {
        if !(0..=i64::from(i32::MAX)).contains(&margin) {
            return Err(invalid_property_value("a cell inset is out of range"));
        }
    }
    if properties.has_shape_properties() && !matches!(edit.target, TextTarget::Shape { .. }) {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedProperty,
            "set_text_properties",
            "drawing properties require a drawing target",
        ));
    }
    Ok(())
}

fn check_characters(value: &str) -> Result<()> {
    if litchi_core::xml::is_xml_text(value) {
        Ok(())
    } else {
        Err(Error::Invalid(
            "text contains a character that XML cannot represent".into(),
        ))
    }
}

// ---------------------------------------------------------------------------
// One-level element views over borrowed bytes
// ---------------------------------------------------------------------------

/// One element inside a parent's byte slice.
#[derive(Debug, Clone)]
struct Node {
    /// Whole element, start tag through end tag.
    span: Range<usize>,
    /// End of the start tag.
    open_end: usize,
    /// Start of the end tag (equal to `span.end` for an empty element).
    close_start: usize,
    empty: bool,
    prefix_len: usize,
    name_len: usize,
}

impl Node {
    fn qname<'x>(&self, xml: &'x [u8]) -> &'x [u8] {
        &xml[self.span.start + 1..self.span.start + 1 + self.name_len]
    }
    fn local<'x>(&self, xml: &'x [u8]) -> &'x [u8] {
        let qname = self.qname(xml);
        if self.prefix_len == 0 {
            qname
        } else {
            &qname[self.prefix_len + 1..]
        }
    }
    fn prefix<'x>(&self, xml: &'x [u8]) -> &'x [u8] {
        &self.qname(xml)[..self.prefix_len]
    }
    fn content(&self) -> Range<usize> {
        self.open_end..self.close_start
    }
}

/// Strict DrawingML percentages carry the percent sign. Transitional
/// PowerPoint stores the integer number of thousandths.
fn percent_lexical(n: i64, strict: bool) -> String {
    if strict {
        format!("{}%", n as f64 / 1000.0)
    } else {
        n.to_string()
    }
}

fn strict_part(xml: &[u8]) -> Result<bool> {
    use quick_xml::name::{Namespace, ResolveResult};
    let mut reader = quick_xml::reader::NsReader::from_reader(xml);
    loop {
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_| invalid("invalid presentation part root"))?;
        match event {
            Event::Start(_) | Event::Empty(_) => {
                return Ok(matches!(
                    ns,
                    ResolveResult::Bound(Namespace(
                        b"http://purl.oclc.org/ooxml/presentationml/main"
                    ))
                ));
            },
            Event::Eof => return Err(invalid("missing presentation part root")),
            _ => {},
        }
    }
}

fn unsupported_property(message: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "set_text_properties",
        message,
    )
}

fn invalid_property_value(message: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::InvalidValue,
        "set_text_properties",
        message,
    )
}

fn invalid(message: &'static str) -> Error {
    Error::Invalid(message.into())
}

/// The qualified name of the element that `xml` starts with, read from its
/// start tag; `None` when `xml` does not begin with a start tag.
fn start_name(xml: &[u8]) -> Option<&[u8]> {
    let name = xml.strip_prefix(b"<")?;
    let end = name
        .iter()
        .position(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>'))?;
    let name = &name[..end];
    if name.is_empty() || matches!(name[0], b'?' | b'!') {
        return None;
    }
    Some(name)
}

/// The prefix of the element that `xml` starts with; see [`start_name`].
fn start_prefix(xml: &[u8]) -> Option<&[u8]> {
    let name = start_name(xml)?;
    let (prefix_len, _) = qname_parts(name);
    Some(&name[..prefix_len])
}

fn qname_parts(name: &[u8]) -> (usize, usize) {
    let prefix_len = name.iter().position(|byte| *byte == b':').unwrap_or(0);
    (prefix_len, name.len())
}

fn element_scope(
    xml: &[u8],
    node: &Node,
    inherited: &NamespaceResolver,
) -> Result<NamespaceResolver> {
    let mut scope = inherited.clone();
    let tag = &xml[node.span.start..node.open_end];
    let mut reader = Reader::from_reader(tag);
    if let Event::Start(tag) | Event::Empty(tag) = reader.read_event()? {
        scope.push(&tag).map_err(|e| Error::Xml(e.to_string()))?;
    }
    Ok(scope)
}

/// Whether `xml` holds a namespace declaration. These checks run on every
/// run's short start tags.
fn declares_namespace(xml: &[u8]) -> bool {
    // Start tags are short and most hold no `x`: one byte search answers
    // them without a substring searcher's setup.
    memchr::memchr_iter(b'x', xml).any(|at| xml[at..].starts_with(b"xmlns"))
}

// An inherited scope may be borrowed until an element shadows a binding.
fn child_scope<'a>(
    xml: &[u8],
    node: &Node,
    scope: Option<&'a NamespaceResolver>,
) -> Result<Option<std::borrow::Cow<'a, NamespaceResolver>>> {
    use std::borrow::Cow;
    let Some(scope) = scope else {
        return Ok(None);
    };
    if !declares_namespace(&xml[node.span.start..node.open_end]) {
        return Ok(Some(Cow::Borrowed(scope)));
    }
    Ok(Some(Cow::Owned(element_scope(xml, node, scope)?)))
}

fn ambiguous_text_target(properties: &TextProperties<'_>) -> Error {
    if properties.character != CharacterFormat::default() {
        return unsupported_property("character formatting requires an unambiguous DrawingML run");
    }
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "the text position includes a foreign sibling",
    )
}

/// Keep foreign children in the gaps between the DrawingML nodes we splice.
fn drawing_children(
    xml: &[u8],
    parent: &Node,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<Node>> {
    guard::resolve(xml, parent, inherited, guard::Namespace::Drawing)
}

fn shape_children(xml: &[u8], parent: &Node, inherited: &NamespaceResolver) -> Result<Vec<Node>> {
    guard::resolve(xml, parent, Some(inherited), guard::Namespace::Presentation)
}

/// Parse the root element of `xml` (which must start at offset 0 after
/// optional whitespace) as a [`Node`].
fn root(xml: &[u8]) -> Result<Node> {
    let mut nodes = elements(xml, 0..xml.len())?;
    if nodes.len() != 1 {
        return Err(invalid("text property edit expected one root element"));
    }
    Ok(nodes.remove(0))
}

/// The direct child elements inside `range` of `xml`.
fn elements(xml: &[u8], range: Range<usize>) -> Result<Vec<Node>> {
    let slice = &xml[range.clone()];
    let base = range.start + litchi_core::xml::ReaderOrigin::of(slice).skipped();
    let mut reader = Reader::from_reader(slice);
    reader.config_mut().check_end_names = true;
    let mut nodes = Vec::new();
    let mut depth = 0usize;
    let mut open: Option<(usize, usize, usize, usize)> = None;
    loop {
        let before = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
        let event = reader
            .read_event()
            .map_err(|_| invalid("text property edit found malformed XML"))?;
        let after = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
        match event {
            Event::Start(start) => {
                if depth == 0 {
                    let (prefix_len, name_len) = qname_parts(start.name().as_ref());
                    open = Some((before, after, prefix_len, name_len));
                }
                depth += 1;
            },
            Event::Empty(start) => {
                if depth == 0 {
                    let (prefix_len, name_len) = qname_parts(start.name().as_ref());
                    nodes.push(Node {
                        span: base + before..base + after,
                        open_end: base + after,
                        close_start: base + after,
                        empty: true,
                        prefix_len,
                        name_len,
                    });
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("text property edit found an unbalanced end tag"))?;
                if depth == 0 {
                    let (start, open_end, prefix_len, name_len) = open
                        .take()
                        .ok_or_else(|| invalid("text property edit lost an element start"))?;
                    nodes.push(Node {
                        span: base + start..base + after,
                        open_end: base + open_end,
                        close_start: base + before,
                        empty: false,
                        prefix_len,
                        name_len,
                    });
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if depth != 0 {
        return Err(invalid("text property edit found an unclosed element"));
    }
    Ok(nodes)
}

fn children(xml: &[u8], node: &Node) -> Result<Vec<Node>> {
    if node.empty {
        Ok(Vec::new())
    } else {
        elements(xml, node.content())
    }
}

fn child<'n>(xml: &[u8], nodes: &'n [Node], local: &[u8]) -> Option<&'n Node> {
    nodes.iter().find(|node| node.local(xml) == local)
}

/// Splices relative to one element slice, applied back to front.
struct Splices(Vec<(Range<usize>, Vec<u8>)>);

impl Splices {
    fn new() -> Self {
        Self(Vec::new())
    }
    fn replace(&mut self, range: Range<usize>, bytes: Vec<u8>) {
        self.0.push((range, bytes));
    }
    fn insert(&mut self, at: usize, bytes: Vec<u8>) {
        self.0.push((at..at, bytes));
    }
    fn apply(mut self, xml: &[u8]) -> Result<Vec<u8>> {
        litchi_core::sort::by_key(&mut self.0, |(range, _)| (range.start, range.end));
        for pair in self.0.windows(2) {
            if pair[0].0.end > pair[1].0.start {
                return Err(invalid("text property edit produced overlapping splices"));
            }
        }
        let mut output = Vec::with_capacity(xml.len() + 64);
        let mut cursor = 0;
        for (range, bytes) in &self.0 {
            output.extend_from_slice(&xml[cursor..range.start]);
            output.extend_from_slice(bytes);
            cursor = range.end;
        }
        output.extend_from_slice(&xml[cursor..]);
        Ok(output)
    }
}

// ---------------------------------------------------------------------------
// Start-tag attribute editing
// ---------------------------------------------------------------------------

fn element_attribute(element: &[u8], key: &[u8]) -> Result<Option<String>> {
    let mut reader = Reader::from_reader(element);
    let (Event::Start(tag) | Event::Empty(tag)) = reader.read_event()? else {
        return Err(invalid("missing properties element"));
    };
    Ok(litchi_ooxml_common::xml::unqualified_attribute_value(
        &tag,
        key,
        reader.decoder(),
    )?)
}

type AttributeEdit<'a> = (&'a [u8], Option<&'a [u8]>);

fn changed_attributes<'a>(
    tag: &[u8],
    changes: &[AttributeEdit<'a>],
) -> Result<Vec<AttributeEdit<'a>>> {
    let mut result = Vec::new();
    if changes.is_empty() {
        return Ok(result);
    }
    let mut reader = Reader::from_reader(tag);
    let (Event::Start(tag) | Event::Empty(tag)) = reader.read_event()? else {
        return Err(invalid("missing property element"));
    };
    for &(key, value) in changes {
        let old =
            litchi_ooxml_common::xml::unqualified_attribute_value(&tag, key, reader.decoder())?;
        let requested = value
            .map(litchi_drawingml::lexical::spanned_string)
            .transpose()?;
        let same = match (old.as_deref(), requested.as_deref()) {
            (Some(old), Some(new)) => {
                litchi_drawingml::lexical::equivalent(tag.local_name().as_ref(), key, old, new)
            },
            (None, None) => true,
            _ => false,
        };
        if !same {
            result.push((key, value));
        }
    }
    Ok(result)
}

/// Rewrite a start tag, setting (`Some`) or removing (`None`) attributes.
/// Untouched attributes keep their exact source spelling.
fn rewrite_start_tag(
    tag: &[u8],
    changes: &[(&[u8], Option<&[u8]>)],
    empty: bool,
) -> Result<Vec<u8>> {
    let changed = changed_attributes(tag, changes)?;
    let changes = changed.as_slice();
    if empty == tag.ends_with(b"/>") && changes.is_empty() {
        return Ok(tag.to_vec());
    }
    let body_end = if tag.ends_with(b"/>") {
        tag.len() - 2
    } else if tag.ends_with(b">") {
        tag.len() - 1
    } else {
        return Err(invalid("text property edit found a malformed start tag"));
    };
    let inner = &tag[1..body_end];
    let name_end = inner
        .iter()
        .position(|byte| byte.is_ascii_whitespace())
        .unwrap_or(inner.len());
    let mut output = Vec::with_capacity(tag.len() + 32);
    output.push(b'<');
    output.extend_from_slice(&inner[..name_end]);
    // Walk raw attributes: name, '=', quoted value.
    let mut cursor = name_end;
    let bytes = inner;
    while cursor < bytes.len() {
        while cursor < bytes.len() && bytes[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if cursor >= bytes.len() {
            break;
        }
        let name_start = cursor;
        while cursor < bytes.len() && bytes[cursor] != b'=' && !bytes[cursor].is_ascii_whitespace()
        {
            cursor += 1;
        }
        let name = &bytes[name_start..cursor];
        while cursor < bytes.len() && bytes[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if bytes.get(cursor) != Some(&b'=') {
            return Err(invalid("text property edit found a malformed attribute"));
        }
        cursor += 1;
        while cursor < bytes.len() && bytes[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        let quote = *bytes
            .get(cursor)
            .ok_or_else(|| invalid("text property edit found a malformed attribute"))?;
        if quote != b'"' && quote != b'\'' {
            return Err(invalid("text property edit found an unquoted attribute"));
        }
        let value_start = cursor;
        cursor += 1;
        while cursor < bytes.len() && bytes[cursor] != quote {
            cursor += 1;
        }
        if cursor >= bytes.len() {
            return Err(invalid(
                "text property edit found an unterminated attribute",
            ));
        }
        cursor += 1;
        if changes.iter().any(|(key, _)| *key == name) {
            continue;
        }
        output.push(b' ');
        output.extend_from_slice(name);
        output.push(b'=');
        output.extend_from_slice(&bytes[value_start..cursor]);
    }
    for (key, value) in changes {
        if let Some(value) = value {
            output.push(b' ');
            output.extend_from_slice(key);
            output.extend_from_slice(b"=\"");
            output.extend_from_slice(value);
            output.push(b'"');
        }
    }
    output.extend_from_slice(if empty { b"/>" } else { b">" });
    Ok(output)
}

fn escape_attribute(value: &str) -> Vec<u8> {
    litchi_drawingml::lexical::escape_attribute(value).into_bytes()
}

fn escape_text(value: &str, maximum: usize) -> Result<Vec<u8>> {
    Ok(super::xml::escape_character_data(value, maximum)?
        .as_bytes()
        .to_vec())
}

fn qualified(prefix: &[u8], local: &str) -> Vec<u8> {
    let mut name = Vec::with_capacity(prefix.len() + local.len() + 1);
    if !prefix.is_empty() {
        name.extend_from_slice(prefix);
        name.push(b':');
    }
    name.extend_from_slice(local.as_bytes());
    name
}

fn srgb_fill(prefix: &[u8], color: Rgb) -> Vec<u8> {
    rgb_element(prefix, "solidFill", color, None)
}

fn rgb_element(prefix: &[u8], name: &str, color: Rgb, alpha: Option<u8>) -> Vec<u8> {
    let fill = qualified(prefix, name);
    let clr = qualified(prefix, "srgbClr");
    let mut output = Vec::with_capacity(64);
    output.push(b'<');
    output.extend_from_slice(&fill);
    output.extend_from_slice(b"><");
    output.extend_from_slice(&clr);
    let [r, g, b] = color.0;
    output.extend_from_slice(format!(r#" val="{r:02X}{g:02X}{b:02X}""#).as_bytes());
    if let Some(alpha) = alpha {
        let alpha = u32::from(alpha) * 100_000 / 255;
        output.extend_from_slice(b"><");
        output.extend_from_slice(&qualified(prefix, "alpha"));
        output.extend_from_slice(format!(" val=\"{alpha}\"/></").as_bytes());
        output.extend_from_slice(&clr);
        output.extend_from_slice(b"></");
    } else {
        output.extend_from_slice(b"/></");
    }
    output.extend_from_slice(&fill);
    output.push(b'>');
    output
}

/// The fill markup of a table cell.
/// Only a simple local paint is equivalent to a requested flat fill.
fn same_cell_fill(
    xml: &[u8],
    tcpr: Option<&Node>,
    requested: Option<CellFill>,
    inherited: Option<&NamespaceResolver>,
) -> Result<bool> {
    let Some(tcpr) = tcpr else {
        return Ok(requested.is_none());
    };
    // The fill slot is read whatever its binding: a paint bound through a
    // reference is the one a decoding reader shows. Other children are not
    // read.
    let children_of_props = guard::filter_consumed(
        xml,
        tcpr,
        &children(xml, tcpr)?,
        inherited,
        guard::Namespace::Drawing,
        guard::Consumed::Matching(&|name: &[u8]| tcpr_rank(name) == 7),
    )?;
    let mut paints = children_of_props
        .iter()
        .filter(|n| tcpr_rank(n.local(xml)) == 7);
    let Some(paint) = paints.next() else {
        return Ok(requested.is_none());
    };
    if paints.next().is_some() {
        return Ok(false);
    }
    if paint.local(xml) == b"noFill" {
        return Ok(requested == Some(CellFill::None));
    }
    if paint.local(xml) != b"solidFill" {
        return Ok(false);
    }
    let prop_scope = inherited.map(|s| element_scope(xml, tcpr, s)).transpose()?;
    let colors = guard::filter_consumed(
        xml,
        paint,
        &children(xml, paint)?,
        prop_scope.as_ref(),
        guard::Namespace::Drawing,
        guard::Consumed::Matching(&|_: &[u8]| true),
    )?;
    let [color] = colors.as_slice() else {
        return Ok(false);
    };
    // Compare the reported alpha byte, preserving the producer's precision
    // and any additional color transforms on an unchanged fill.
    let value = element_attribute(&xml[color.span.clone()], b"val")?;
    let Some(value) = value else { return Ok(false) };
    Ok(match (color.local(xml), requested) {
        (b"srgbClr", Some(fill @ (CellFill::Rgb(_) | CellFill::Rgba(_, _)))) => {
            let (rgb, alpha) = match fill {
                CellFill::Rgb(rgb) => (rgb, 255),
                CellFill::Rgba(rgb, alpha) => (rgb, alpha),
                _ => unreachable!(),
            };
            let mut current = 255;
            for transform in children(xml, color)? {
                if transform.local(xml) == b"alpha"
                    && let Some(raw) = element_attribute(&xml[transform.span], b"val")?
                    && let Some(a) = crate::table::shape::opacity_byte(raw.as_bytes())
                {
                    current = a;
                }
            }
            current == alpha && crate::table::shape::parse_rgb(value.as_bytes()).ok() == Some(rgb.0)
        },
        (b"schemeClr", Some(CellFill::Scheme(scheme))) => value.trim() == scheme.token(),
        _ => false,
    })
}

fn cell_fill(prefix: &[u8], fill: CellFill, strict: bool) -> Result<Vec<u8>> {
    Ok(match fill {
        CellFill::Linear(colors, angle) => {
            litchi_drawingml::fill::linear_xml(prefix, &colors, &[], angle, strict, false)?
                .into_bytes()
        },
        CellFill::Rgb(color) => srgb_fill(prefix, color),
        CellFill::Rgba(color, alpha) => rgb_element(prefix, "solidFill", color, Some(alpha)),
        CellFill::Scheme(scheme) => {
            let fill = qualified(prefix, "solidFill");
            let mut output = b"<".to_vec();
            output.extend_from_slice(&fill);
            output.extend_from_slice(b"><");
            output.extend_from_slice(&qualified(prefix, "schemeClr"));
            output.extend_from_slice(b" val=\"");
            output.extend_from_slice(scheme.token().as_bytes());
            output.extend_from_slice(b"\"/></");
            output.extend_from_slice(&fill);
            output.push(b'>');
            output
        },
        CellFill::None => {
            let mut output = b"<".to_vec();
            output.extend_from_slice(&qualified(prefix, "noFill"));
            output.extend_from_slice(b"/>");
            output
        },
    })
}

fn typeface(prefix: &[u8], local: &str, face: &str) -> Vec<u8> {
    let mut output = Vec::with_capacity(32 + face.len());
    output.push(b'<');
    output.extend_from_slice(&qualified(prefix, local));
    output.extend_from_slice(b" typeface=\"");
    output.extend_from_slice(&escape_attribute(face));
    output.extend_from_slice(b"\"/>");
    output
}

// ---------------------------------------------------------------------------
// Properties elements with schema-ordered children
// ---------------------------------------------------------------------------

fn rpr_rank(local: &[u8]) -> u8 {
    match local {
        b"ln" => 0,
        b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill" => 1,
        b"effectLst" | b"effectDag" => 2,
        b"highlight" => 3,
        b"uLnTx" | b"uLn" => 4,
        b"uFillTx" | b"uFill" => 5,
        b"latin" => 6,
        b"ea" => 7,
        b"cs" => 8,
        b"sym" => 9,
        b"hlinkClick" => 10,
        b"hlinkMouseOver" => 11,
        b"rtl" => 12,
        _ => 13,
    }
}

fn tcpr_rank(local: &[u8]) -> u8 {
    match local {
        b"lnL" => 0,
        b"lnR" => 1,
        b"lnT" => 2,
        b"lnB" => 3,
        b"lnTlToBr" => 4,
        b"lnBlToTr" => 5,
        b"cell3D" => 6,
        b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill" => 7,
        b"headers" => 8,
        _ => 9,
    }
}

/// A requested change to the children of a properties element: replace
/// every child of `rank` with `bytes` (or remove them for `None`).
struct ChildChange {
    rank: u8,
    bytes: Option<Vec<u8>>,
}

/// Rewrite a properties element (`a:rPr`, `a:pPr`, `a:tcPr`, …) whose bytes
/// are `element`, applying attribute and ranked child changes.
fn rewrite_properties(
    element: &[u8],
    attributes: &[(&[u8], Option<&[u8]>)],
    child_changes: &[ChildChange],
    rank: fn(&[u8]) -> u8,
) -> Result<Vec<u8>> {
    rewrite_scoped_properties(element, attributes, child_changes, rank, None)
}

fn rewrite_scoped_properties(
    element: &[u8],
    attributes: &[(&[u8], Option<&[u8]>)],
    child_changes: &[ChildChange],
    rank: fn(&[u8]) -> u8,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(element)?;
    let physical = children(element, &node)?;
    // Attributes alone read no child: an unrelated child stays as it is,
    // whatever its namespace.
    // The edit reads the slots it changes; a child in another slot, in any
    // namespace, stays as it is.
    let changed_slot = |name: &[u8]| {
        let kid_rank = rank(name);
        child_changes.iter().any(|change| change.rank == kid_rank)
    };
    let owned_scope = child_scope(element, &node, inherited)?;
    let scope = owned_scope.as_deref();
    let kids = guard::filter_scoped(
        element,
        &node,
        &physical,
        scope,
        guard::Namespace::Drawing,
        guard::Consumed::Matching(&changed_slot),
    )?;
    // A child whose binding decodes to DrawingML holds its place in the
    // schema order for a reader that decodes it: an inserted child is
    // ordered among those too.
    let kids = if child_changes.is_empty() {
        kids
    } else {
        guard::with_decoded_scoped(
            element,
            &physical,
            kids,
            scope,
            guard::Namespace::Drawing,
            None,
        )?
    };
    let mut pending = Vec::new();
    for change in child_changes {
        let mut matching = kids
            .iter()
            .filter(|kid| rank(kid.local(element)) == change.rank);
        let existing = matching.next();
        if matching.next().is_some() {
            return Err(unsupported_property(
                "multiple property elements occupy the same slot",
            ));
        }
        let same = match (existing, change.bytes.as_deref()) {
            (Some(old), Some(new)) => {
                same_property_element(&element[old.span.clone()], new, scope)?
            },
            (None, None) => true,
            _ => false,
        };
        if !same {
            guard::change(
                element,
                node.local(element),
                existing,
                change.bytes.as_deref(),
                scope,
            )?;
            pending.push(change);
        }
    }
    let start = &element[node.span.start..node.open_end];
    if pending.is_empty() && changed_attributes(start, attributes)?.is_empty() {
        return Ok(element.to_vec());
    }
    let has_new_children = pending.iter().any(|change| change.bytes.is_some());
    let remaining = kids
        .iter()
        .filter(|kid| {
            let kid_rank = rank(kid.local(element));
            !pending.iter().any(|change| change.rank == kid_rank)
        })
        .count();
    // The gaps between indexed elements can contain comments or processing
    // instructions. Keep the original content around a removed last child.
    let mut cursor = node.open_end;
    let contiguous = kids.iter().all(|kid| {
        let adjacent = cursor == kid.span.start;
        cursor = kid.span.end;
        adjacent
    });
    let empty = remaining == 0
        && !has_new_children
        && (node.empty || (contiguous && cursor == node.close_start));
    let start_tag = rewrite_start_tag(&element[node.span.start..node.open_end], attributes, empty)?;
    if empty {
        return Ok(start_tag);
    }
    let mut output = Vec::with_capacity(element.len() + 64);
    output.extend_from_slice(&start_tag);
    litchi_core::sort::by_key(&mut pending, |change| change.rank);
    let mut cursor = node.open_end;
    let mut pending_index = 0;
    for kid in &kids {
        let kid_rank = rank(kid.local(element));
        // Insert new children ranked before this kid.
        while pending_index < pending.len() && pending[pending_index].rank < kid_rank {
            output.extend_from_slice(&element[cursor..kid.span.start]);
            cursor = kid.span.start;
            if let Some(bytes) = &pending[pending_index].bytes {
                output.extend_from_slice(bytes);
            }
            pending_index += 1;
        }
        output.extend_from_slice(&element[cursor..kid.span.start]);
        cursor = kid.span.end;
        if let Some(change) = pending.iter().find(|change| change.rank == kid_rank) {
            // Admission established a single physical child for the slot.
            if pending_index < pending.len() && pending[pending_index].rank == kid_rank {
                if let Some(bytes) = &change.bytes {
                    output.extend_from_slice(bytes);
                }
                pending_index += 1;
            }
        } else {
            output.extend_from_slice(&element[kid.span.clone()]);
        }
    }
    let close_start = if node.empty {
        element.len()
    } else {
        node.close_start
    };
    output.extend_from_slice(&element[cursor.min(close_start)..close_start]);
    while pending_index < pending.len() {
        if let Some(bytes) = &pending[pending_index].bytes {
            output.extend_from_slice(bytes);
        }
        pending_index += 1;
    }
    output.extend_from_slice(b"</");
    output.extend_from_slice(node.qname(element));
    output.push(b'>');
    Ok(output)
}

fn bool_value(value: bool) -> &'static [u8] {
    if value { b"1" } else { b"0" }
}

/// Rewrite an `a:rPr` (or `a:endParaRPr`) element's bytes.
fn rewrite_rpr(element: &[u8], prefix: &[u8], properties: &TextProperties<'_>) -> Result<Vec<u8>> {
    rewrite_scoped_rpr(element, prefix, properties, None)
}
fn rewrite_scoped_rpr(
    element: &[u8],
    prefix: &[u8],
    properties: &TextProperties<'_>,
    scope: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    // A property block can rebind the prefix of its enclosing run.
    let prefix = if scope.is_some() {
        match start_prefix(element) {
            Some(prefix) => prefix,
            None => root(element)?.prefix(element),
        }
    } else {
        prefix
    };
    let size;
    let mut attributes: Vec<(&[u8], Option<&[u8]>)> = Vec::new();
    if let Some(bold) = properties.bold {
        attributes.push((b"b", bold.map(bool_value)));
    }
    if let Some(italic) = properties.italic {
        attributes.push((b"i", italic.map(bool_value)));
    }
    if let Some(value) = properties.size {
        size = value.map(|value| value.to_string());
        attributes.push((b"sz", size.as_deref().map(str::as_bytes)));
    }
    if let Some(value) = properties.underline {
        attributes.push((b"u", value.map(|value| value.dml().as_bytes())));
    }
    if let Some(value) = properties.strike {
        attributes.push((b"strike", value.map(|value| value.token().as_bytes())));
    }
    let mut changes = Vec::new();
    if let Some(color) = properties.color {
        changes.push(ChildChange {
            rank: 1,
            bytes: color.map(|color| {
                rgb_element(prefix, "solidFill", color, properties.character.color_alpha)
            }),
        });
    }
    let extra = &properties.character;
    if let Some(fill) = extra.glyphs.and_then(|glyphs| glyphs.fill.as_ref()) {
        changes.push(GlyphFormat::fill_change(
            fill.as_ref(),
            element,
            prefix,
            properties.strict,
        )?);
    }
    if let Some(outline) = extra.glyphs.and_then(|glyphs| glyphs.outline) {
        changes.push(GlyphOutline::change(
            outline,
            element,
            prefix,
            properties.strict,
            scope,
        )?);
    }
    if let Some(value) = extra.caps {
        attributes.push((b"cap", value.map(|v| v.token().as_bytes())));
    }
    let lang = extra.language.map(|v| v.map(escape_attribute));
    if let Some(value) = &lang {
        attributes.push((b"lang", value.as_deref()));
    }
    let numbers = [
        (
            b"spc".as_slice(),
            extra.spacing.map(|v| v.map(|n| n.get().to_string())),
        ),
        (b"kern", extra.kerning.map(|v| v.map(|n| n.to_string()))),
        (
            b"baseline",
            extra
                .baseline
                .map(|v| v.map(|n| percent_lexical(i64::from(n), properties.strict))),
        ),
    ];
    for (name, value) in &numbers {
        if let Some(value) = value {
            attributes.push((name, value.as_deref().map(str::as_bytes)));
        }
    }
    if let Some(value) = extra.highlight {
        changes.push(ChildChange {
            rank: 3,
            bytes: value.map(|v| rgb_element(prefix, "highlight", v, extra.highlight_alpha)),
        });
    }
    if properties.font.is_some()
        || properties.latin.is_some()
        || extra.east_asian.is_some()
        || extra.complex_script.is_some()
    {
        let faces = [
            ("latin", properties.latin),
            ("ea", extra.east_asian),
            ("cs", extra.complex_script),
        ];
        // The edit reads the typeface slots it sets; a typeface bound
        // through a reference is the one in its slot.
        let changed = |name: &[u8]| {
            faces
                .iter()
                .any(|(face, value)| face.as_bytes() == name && value.or(properties.font).is_some())
        };
        let node = root(element)?;
        let kids = guard::filter_consumed(
            element,
            &node,
            &children(element, &node)?,
            scope,
            guard::Namespace::Drawing,
            guard::Consumed::Matching(&changed),
        )?;
        for (name, face) in faces {
            if let Some(value) = face.or(properties.font) {
                let bytes = value
                    .map(|face| {
                        if let Some(current) = child(element, &kids, name.as_bytes()) {
                            let current = &element[current.span.clone()];
                            if element_attribute(current, b"typeface")?.as_deref() == Some(face) {
                                return Ok(current.to_vec());
                            }
                            let escaped = escape_attribute(face);
                            rewrite_properties(
                                current,
                                // The panose, pitch family and charset
                                // describe the previous typeface.
                                &[
                                    (b"typeface", Some(escaped.as_slice())),
                                    (b"panose", None),
                                    (b"pitchFamily", None),
                                    (b"charset", None),
                                ],
                                &[],
                                |_| 0,
                            )
                        } else {
                            Ok(typeface(prefix, name, face))
                        }
                    })
                    .transpose()?;
                changes.push(ChildChange {
                    rank: rpr_rank(name.as_bytes()),
                    bytes,
                });
            }
        }
    }
    rewrite_scoped_properties(element, &attributes, &changes, rpr_rank, scope)
}

fn alignment_token(value: Alignment) -> &'static [u8] {
    match value {
        Alignment::Left => b"l",
        Alignment::Center => b"ctr",
        Alignment::Right => b"r",
        Alignment::Justified => b"just",
        Alignment::JustifiedLow => b"justLow",
        Alignment::Distributed => b"dist",
        Alignment::ThaiDistributed => b"thaiDist",
    }
}

// ---------------------------------------------------------------------------
// Runs, paragraphs, bodies
// ---------------------------------------------------------------------------

/// Refuse a text replacement of `range` of `owner` (a paragraph) when one of
/// its children there is not a run or a line break: a field (`a:fld`) or
/// any other markup would be lost. Paragraph and end-of- paragraph properties
/// are kept by the rewrites. `physical` are all children of the paragraph and
/// `visible` those resolved in its document scope: an invisible namesake of a
/// run would be discarded with its visible neighbours.
fn check_replaceable(
    owner: &[u8],
    physical: &[Node],
    visible: &[Node],
    range: &Range<usize>,
) -> Result<()> {
    // `visible` is an ordered subsequence of `physical`: one cursor
    // advances through both.
    let mut seen = visible.iter().peekable();
    for kid in physical {
        let is_visible = seen.peek().is_some_and(|node| node.span == kid.span);
        if is_visible {
            seen.next();
        }
        if range.contains(&kid.span.start)
            && (!is_visible || !matches!(kid.local(owner), b"r" | b"br" | b"pPr" | b"endParaRPr"))
        {
            return Err(dropped_content());
        }
    }
    Ok(())
}

/// Whether the edit only replaces text: it reads its templates and the
/// replaced children by name, as an unformatted replacement always has.
fn plain_text(properties: &TextProperties<'_>) -> bool {
    properties.text.is_some()
        && !properties.has_run_properties()
        && !properties.has_paragraph_properties()
        && properties.frame == TextFrameFormat::default()
}

/// The one child of `parent` named `name`, by name alone. Two namesakes
/// leave the template ambiguous.
fn named_template(xml: &[u8], kids: &[Node], name: &[u8]) -> Result<Option<Node>> {
    let mut found = kids.iter().filter(|kid| kid.local(xml) == name);
    let first = found.next().cloned();
    if found.next().is_some() {
        return Err(unsupported_property(
            "the property has competing or non-navigable XML owners",
        ));
    }
    Ok(first)
}

/// Every child of a text body in the replaced paragraph range must be a
/// visible paragraph. `visible` is an ordered subsequence of `physical`.
fn check_paragraphs_replaceable(
    body: &[u8],
    physical: &[Node],
    visible: &[Node],
    range: &Range<usize>,
) -> Result<()> {
    let mut seen = visible.iter().peekable();
    for kid in physical {
        let is_visible = seen.peek().is_some_and(|node| node.span == kid.span);
        if is_visible {
            seen.next();
        }
        if range.contains(&kid.span.start) && (!is_visible || kid.local(body) != b"p") {
            return Err(dropped_content());
        }
    }
    Ok(())
}

fn dropped_content() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "the replaced text holds a field (a:fld) or other markup that is not a run \
                 or a line break; set the text of its runs instead",
    )
}

fn is_run(local: &[u8]) -> bool {
    matches!(local, b"r" | b"br" | b"fld")
}

/// Rewrite one run element (`a:r`, `a:br`, `a:fld`) for run properties and
/// optional replacement text.
pub(super) fn rewrite_run(
    run: &[u8],
    properties: &TextProperties<'_>,
    text: Option<&str>,
) -> Result<Vec<u8>> {
    rewrite_scoped_run(run, properties, text, None)
}

fn rewrite_scoped_run(
    run: &[u8],
    properties: &TextProperties<'_>,
    text: Option<&str>,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(run)?;
    let prefix = node.prefix(run).to_vec();
    let field = node.local(run) == b"fld";
    if text.is_some() && node.local(run) != b"r" && !field {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "run text applies to a text run (a:r) or a field's cached result (a:fld)",
        ));
    }
    // A run edit reads only its property block and, for new text, its text
    // element: any other child stays as it is, whatever its namespace.
    let formatted = properties.has_run_properties();
    let consumed: &[&[u8]] = match (formatted, text.is_some()) {
        (true, true) => &[b"rPr", b"t"],
        (true, false) => &[b"rPr"],
        (false, _) => &[b"t"],
    };
    let scope = child_scope(run, &node, inherited)?;
    let kids = guard::filter_scoped(
        run,
        &node,
        &children(run, &node)?,
        scope.as_deref(),
        guard::Namespace::Drawing,
        guard::Consumed::Only(consumed),
    )?;
    if properties.keep_markup
        && text.is_some()
        && let Some(t) = child(run, &kids, b"t")
    {
        // Only the text element's content is replaced: it must be the
        // character data the reader decodes, never a comment, processing
        // instruction or element the replacement would discard.
        decoded_text(run, t, marked_text)?;
    }
    let mut splices = Splices::new();
    let mut body = run.to_vec();
    let mut node = node;
    let originally_empty = node.empty;
    if originally_empty {
        // `<a:br/>` → `<a:br></a:br>` so a properties child can be inserted.
        if !formatted && text.is_none() {
            return Ok(run.to_vec());
        }
        let qname = node.qname(run).to_vec();
        let mut expanded = run[..run.len() - 2].to_vec();
        expanded.push(b'>');
        let open_end = expanded.len();
        expanded.extend_from_slice(b"</");
        expanded.extend_from_slice(&qname);
        expanded.push(b'>');
        body = expanded;
        node = Node {
            span: 0..body.len(),
            open_end,
            close_start: open_end,
            empty: false,
            prefix_len: node.prefix_len,
            name_len: node.name_len,
        };
    }
    if formatted {
        match child(&body, &kids, b"rPr") {
            Some(rpr) if !kids.is_empty() => {
                let replaced = rewrite_scoped_rpr(
                    &body[rpr.span.clone()],
                    &prefix,
                    properties,
                    scope.as_deref(),
                )?;
                splices.replace(rpr.span.clone(), replaced);
            },
            _ => {
                let mut empty = b"<".to_vec();
                empty.extend_from_slice(&qualified(&prefix, "rPr"));
                empty.extend_from_slice(b"/>");
                let created = rewrite_scoped_rpr(&empty, &prefix, properties, scope.as_deref())?;
                if created != empty {
                    splices.insert(node.open_end, created);
                } else if originally_empty && text.is_none() {
                    return Ok(run.to_vec());
                }
            },
        }
    }
    if let Some(text) = text {
        let escaped = escape_text(text, text.len().saturating_mul(6).max(16))?;
        let Some(t) = child(&body, &kids, b"t") else {
            if !field || node.empty {
                return Err(invalid("a text run has no a:t element"));
            }
            // A field without a cached result: its a:t follows a:rPr and
            // a:pPr.
            let mut element = b"<".to_vec();
            element.extend_from_slice(&qualified(&prefix, "t"));
            element.push(b'>');
            element.extend_from_slice(&escaped);
            element.extend_from_slice(b"</");
            element.extend_from_slice(&qualified(&prefix, "t"));
            element.push(b'>');
            splices.insert(node.close_start, element);
            return splices.apply(&body);
        };
        let qname = t.qname(&body).to_vec();
        let mut element = b"<".to_vec();
        element
            .extend_from_slice(&body[t.span.start + 1..t.open_end - if t.empty { 2 } else { 1 }]);
        element.push(b'>');
        element.extend_from_slice(&escaped);
        element.extend_from_slice(b"</");
        element.extend_from_slice(&qname);
        element.push(b'>');
        splices.replace(t.span.clone(), element);
    }
    splices.apply(&body)
}

/// Split a text run so that bytes `span` of its text are a run of their
/// own, with `properties` (and their replacement text) applied to it; the
/// other parts keep the run's markup with their part of the text.
fn split_run(
    run: &[u8],
    span: Range<usize>,
    properties: &TextProperties<'_>,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(run)?;
    if node.local(run) != b"r" {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "a run span applies to a text run (a:r)",
        ));
    }
    let physical = children(run, &node)?;
    let kids = guard::filter_consumed(
        run,
        &node,
        &physical,
        inherited,
        guard::Namespace::Drawing,
        guard::Consumed::Only(&[b"rPr", b"t"]),
    )?;
    let text = splittable_text(run, &physical, &kids)?;
    if span.start >= span.end
        || span.end > text.len()
        || !text.is_char_boundary(span.start)
        || !text.is_char_boundary(span.end)
    {
        return Err(Error::Invalid(
            "a run span lies outside its run's text or off a character boundary".into(),
        ));
    }
    // Every part of a split repeats the run's markup: it must hold nothing
    // that has to occur once. A span covering the whole text writes one run.
    let once = if span.start > 0 || span.end < text.len() {
        guard::repeatable(run, &node, inherited, node.prefix(run), false)?
    } else {
        Vec::new()
    };
    // The first part keeps the comments and processing instructions; the
    // others are written from a copy without them.
    let rest = if once.is_empty() {
        std::borrow::Cow::Borrowed(run)
    } else {
        guard::ordered_ranges(&once, run.len())?;
        let mut stripped = Vec::with_capacity(run.len());
        let mut cursor = 0;
        for range in &once {
            stripped.extend_from_slice(&run[cursor..range.start]);
            cursor = range.end;
        }
        stripped.extend_from_slice(&run[cursor..]);
        std::borrow::Cow::Owned(stripped)
    };
    let plain = TextProperties::default();
    let mut output = Vec::with_capacity(run.len() * 3);
    let mut source = run;
    if span.start > 0 {
        output.extend_from_slice(&rewrite_scoped_run(
            source,
            &plain,
            Some(&text[..span.start]),
            inherited,
        )?);
        source = &rest;
    }
    let middle = properties.text.unwrap_or(&text[span.clone()]);
    output.extend_from_slice(&rewrite_scoped_run(
        source,
        properties,
        Some(middle),
        inherited,
    )?);
    if span.end < text.len() {
        output.extend_from_slice(&rewrite_scoped_run(
            &rest,
            &plain,
            Some(&text[span.end..]),
            inherited,
        )?);
    }
    Ok(output)
}

/// The decoded text of a run that a span edit may split. Only its
/// properties and its text may be repeated, and the text must be character
/// data the reader decodes (plain text, references and character data
/// sections): a comment, processing instruction or nested element has no
/// offset in that text. `physical` are the run's children and `kids` the
/// ones it resolved.
fn splittable_text(run: &[u8], physical: &[Node], kids: &[Node]) -> Result<String> {
    if physical.len() != kids.len()
        || kids
            .iter()
            .any(|kid| !matches!(kid.local(run), b"rPr" | b"t"))
    {
        return Err(unsplittable());
    }
    let t = child(run, kids, b"t").ok_or_else(|| invalid("a text run has no a:t element"))?;
    decoded_text(run, t, unsplittable)
}

fn marked_text() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "the replaced run text holds a comment, processing instruction or element that the \
         replacement would discard",
    )
}

fn unsplittable() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "a run span cannot split a run holding markup other than its properties and plain text",
    )
}

/// The decoded content of the text element `t` of `run`, refusing with
/// `refused` content a replacement or split would lose: a comment,
/// processing instruction or element, and a literal carriage return, which
/// a reader normalizes away.
fn decoded_text(run: &[u8], t: &Node, refused: fn() -> Error) -> Result<String> {
    if t.empty {
        return Ok(String::new());
    }
    let content = &run[t.content()];
    if !content.contains(&b'<') {
        let raw = std::str::from_utf8(content).map_err(|_| invalid("run text is not UTF-8"))?;
        if raw.contains('\r') {
            return Err(refused());
        }
        return Ok(quick_xml::escape::unescape(raw)
            .map_err(|_| invalid("run text holds an unknown entity"))?
            .into_owned());
    }
    // The content is not a document: a leading U+FEFF is character data,
    // which a reader would take for a byte-order mark and drop.
    let mut escaped = String::with_capacity(content.len());
    let mut rest = content;
    while let Some(after) = rest.strip_prefix("\u{feff}".as_bytes()) {
        escaped.push('\u{feff}');
        rest = after;
    }
    let mut reader = Reader::from_reader(rest);
    reader.config_mut().trim_text(false);
    loop {
        match reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?
        {
            Event::Text(text) => {
                escaped.push_str(
                    std::str::from_utf8(&text).map_err(|_| invalid("run text is not UTF-8"))?,
                );
            },
            Event::GeneralRef(reference) => {
                escaped.push('&');
                escaped.push_str(
                    std::str::from_utf8(&reference)
                        .map_err(|_| invalid("run text is not UTF-8"))?,
                );
                escaped.push(';');
            },
            Event::CData(data) => {
                let data =
                    std::str::from_utf8(&data).map_err(|_| invalid("run text is not UTF-8"))?;
                escaped.push_str(&quick_xml::escape::escape(data));
            },
            Event::Eof => break,
            _ => return Err(refused()),
        }
    }
    if escaped.contains('\r') {
        return Err(refused());
    }
    Ok(quick_xml::escape::unescape(&escaped)
        .map_err(|_| invalid("run text holds an unknown entity"))?
        .into_owned())
}

/// Build a fresh text run carrying `rpr` (raw, possibly empty).
fn new_run(prefix: &[u8], rpr: &[u8], text: &str) -> Result<Vec<u8>> {
    let r = qualified(prefix, "r");
    let t = qualified(prefix, "t");
    let escaped = escape_text(text, text.len().saturating_mul(6).max(16))?;
    let mut output = Vec::with_capacity(32 + rpr.len() + escaped.len());
    output.push(b'<');
    output.extend_from_slice(&r);
    output.push(b'>');
    output.extend_from_slice(rpr);
    output.push(b'<');
    output.extend_from_slice(&t);
    output.push(b'>');
    output.extend_from_slice(&escaped);
    output.extend_from_slice(b"</");
    output.extend_from_slice(&t);
    output.extend_from_slice(b"></");
    output.extend_from_slice(&r);
    output.push(b'>');
    Ok(output)
}

fn new_break(prefix: &[u8], rpr: &[u8]) -> Vec<u8> {
    let br = qualified(prefix, "br");
    let mut output = Vec::with_capacity(16 + rpr.len());
    output.push(b'<');
    output.extend_from_slice(&br);
    if rpr.is_empty() {
        output.extend_from_slice(b"/>");
    } else {
        output.push(b'>');
        output.extend_from_slice(rpr);
        output.extend_from_slice(b"</");
        output.extend_from_slice(&br);
        output.push(b'>');
    }
    output
}

/// The `a:rPr` of the paragraph's first visible text run, or nothing. The
/// properties are resolved in the run's scope like every edited property,
/// and keep the run's namespace declarations when they move to a new run.
/// `kids` are the paragraph's visible children and `scope` the scope of its
/// content.
fn first_run_properties(
    paragraph: &[u8],
    kids: &[Node],
    scope: Option<&NamespaceResolver>,
    plain: bool,
) -> Result<Vec<u8>> {
    let Some(run) = kids.iter().find(|kid| kid.local(paragraph) == b"r") else {
        return Ok(Vec::new());
    };
    let rpr = if plain {
        // Unformatted text copies the run's own properties as they are.
        named_template(paragraph, &children(paragraph, run)?, b"rPr")?
    } else {
        // The template is the run's property block alone: its text element
        // is replaced, so a text element in any namespace does not compete.
        let run_kids = guard::filter_consumed(
            paragraph,
            run,
            &children(paragraph, run)?,
            scope,
            guard::Namespace::Drawing,
            guard::Consumed::Only(&[b"rPr"]),
        )?;
        child(paragraph, &run_kids, b"rPr").cloned()
    };
    let Some(rpr) = rpr else {
        return Ok(Vec::new());
    };
    inherit_declarations(
        &paragraph[run.span.start..run.open_end],
        paragraph[rpr.span.clone()].to_vec(),
    )
}

/// Rewrite one paragraph: alignment, run properties on the selected runs,
/// and optional replacement text for the whole paragraph or one run.
fn rewrite_paragraph(
    paragraph: &[u8],
    run: Option<usize>,
    span: Option<Range<usize>>,
    properties: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    rewrite_scoped_paragraph(paragraph, run, span, properties, None)
}

/// Give the end mark of a paragraph the format its runs take, as an editor
/// does. With another format there, PowerPoint calls the format of the
/// paragraph mixed and types text at the end in that of the mark.
///
/// A mark that cannot take the format stays as it is: no text shows it.
fn format_mark(
    paragraph: &[u8],
    kids: &[Node],
    properties: &TextProperties<'_>,
    scope: Option<&NamespaceResolver>,
    splices: &mut Splices,
) {
    if let Some(mark) = child(paragraph, kids, b"endParaRPr") {
        let element = &paragraph[mark.span.clone()];
        if let Ok(after) = root(element)
            .and_then(|node| rewrite_scoped_rpr(element, node.prefix(element), properties, scope))
            && after != element
        {
            splices.replace(mark.span.clone(), after);
        }
    }
}

fn rewrite_scoped_paragraph(
    paragraph: &[u8],
    run: Option<usize>,
    span: Option<Range<usize>>,
    properties: &TextProperties<'_>,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(paragraph)?;
    let prefix = node.prefix(paragraph).to_vec();
    let physical = children(paragraph, &node)?;
    let plain = plain_text(properties);
    let owned_scope = child_scope(paragraph, &node, inherited)?;
    let scope = owned_scope.as_deref();
    let kids = if run.is_some() {
        // A run edit reads only the paragraph's runs, never its properties.
        guard::filter_scoped(
            paragraph,
            &node,
            &physical,
            scope,
            guard::Namespace::Drawing,
            guard::Consumed::Only(&[]),
        )?
    } else if plain {
        // Plain replacement text reads the children by name and keeps the
        // paragraph properties as they are.
        physical.clone()
    } else if properties.text.is_none() && !properties.has_paragraph_properties() {
        // Run formatting reads the runs and, in an empty paragraph, its
        // end-of-paragraph mark: never the paragraph properties.
        guard::filter_scoped(
            paragraph,
            &node,
            &physical,
            scope,
            guard::Namespace::Drawing,
            guard::Consumed::Only(&[b"endParaRPr"]),
        )?
    } else {
        // Paragraph formatting reads every property slot. Replacement text
        // reads the paragraph properties only to place new runs after them,
        // and its template inside the first run: a property block or text
        // element bound through a reference is the one there.
        guard::filter_scoped(
            paragraph,
            &node,
            &physical,
            scope,
            guard::Namespace::Drawing,
            if properties.has_paragraph_properties() {
                guard::Consumed::All
            } else {
                guard::Consumed::Only(&[b"pPr"])
            },
        )?
    };
    // Formatting every run of the paragraph includes the runs whose binding
    // only decodes to DrawingML: a reader that decodes it formats them too.
    // Replacement text removes them with the other runs, as such a reader
    // would otherwise still show their text.
    // A path position is the physical position among every run-like child,
    // those bound to DrawingML only through a character reference included,
    // as main's writer counts them.
    const RUN_LIKE: &[&[u8]] = &[b"r", b"br", b"fld"];
    let kids = if (run.is_some() && properties.kind_position)
        || (run.is_none()
            && !plain
            && (properties.text.is_some() || properties.has_run_properties()))
    {
        guard::with_decoded_scoped(
            paragraph,
            &physical,
            kids,
            scope,
            guard::Namespace::Drawing,
            Some(RUN_LIKE),
        )?
    } else {
        kids
    };
    let mut splices = Splices::new();
    if let Some(run) = run {
        let mut runs = kids.iter().filter(|kid| is_run(kid.local(paragraph)));
        let selected = runs.nth(run);
        let target = selected.ok_or_else(|| Error::IndexOutOfBounds {
            index: run,
            len: kids
                .iter()
                .filter(|kid| is_run(kid.local(paragraph)))
                .count(),
        })?;
        // An invisible run before the target would shift its ordinal. The
        // visible children are an ordered subsequence of the physical ones.
        let mut visible = kids.iter().peekable();
        let kind = target.local(paragraph);
        for kid in physical
            .iter()
            .take_while(|kid| kid.span.start <= target.span.start)
        {
            if visible.peek().is_some_and(|seen| seen.span == kid.span) {
                visible.next();
            } else if is_run(kid.local(paragraph))
                && (!properties.kind_position || kid.local(paragraph) == kind)
            {
                return Err(ambiguous_text_target(properties));
            }
        }
        let element = &paragraph[target.span.clone()];
        let whole = span.is_none();
        let replaced = match span {
            Some(span) => split_run(element, span, properties, scope)?,
            None => rewrite_scoped_run(element, properties, properties.text, scope)?,
        };
        // Formatting that only respells the run leaves the paragraph as it
        // is. Comparing the run alone keeps a long paragraph's edit linear.
        if whole && properties.text.is_none() && same_property_element(element, &replaced, scope)? {
            return Ok(paragraph.to_vec());
        }
        splices.replace(target.span.clone(), replaced);
        return splices.apply(paragraph);
    }
    if properties.has_paragraph_properties() {
        let ppr = child(paragraph, &kids, b"pPr");
        let name = qualified(&prefix, "pPr");
        let empty = [b"<", name.as_slice(), b"/>"].concat();
        let before = ppr.map_or(empty.as_slice(), |p| &paragraph[p.span.clone()]);
        let after =
            paragraph_format::rewrite(before, root(before)?.prefix(before), properties, scope)?;
        if before != after {
            if let Some(ppr) = ppr {
                splices.replace(ppr.span.clone(), after);
            } else {
                splices.insert(node.open_end, after);
            }
        }
    }
    if let Some(text) = properties.text {
        // The template is the first run replaced, whatever its binding: its
        // formatting is the one a decoding reader showed for the text.
        let template = first_run_properties(paragraph, &kids, scope, plain)?;
        let template = if properties.has_run_properties() {
            let base = if template.is_empty() {
                let mut empty = b"<".to_vec();
                empty.extend_from_slice(&qualified(&prefix, "rPr"));
                empty.extend_from_slice(b"/>");
                empty
            } else {
                template
            };
            rewrite_scoped_rpr(&base, &prefix, properties, scope)?
        } else {
            template
        };
        if properties.has_run_properties() {
            format_mark(paragraph, &kids, properties, scope, &mut splices);
        }
        let lines: Vec<&str> = text_lines(text).collect();
        let copies = lines.len() - 1 + lines.iter().filter(|line| !line.is_empty()).count();
        // The first copy keeps the template's comments and processing
        // instructions; the others leave them out.
        let notes = repeatable_template(&template, scope, &prefix, copies)?;
        let later = expanded::without(&template, &notes);
        let mut runs = Vec::new();
        let mut first = true;
        let copy = |first: &mut bool| -> &[u8] {
            if std::mem::take(first) {
                &template
            } else {
                &later
            }
        };
        for (index, line) in lines.iter().enumerate() {
            if index > 0 {
                runs.extend_from_slice(&new_break(&prefix, copy(&mut first)));
            }
            if !line.is_empty() {
                runs.extend_from_slice(&new_run(&prefix, copy(&mut first), line)?);
            }
        }
        let run_nodes: Vec<&Node> = kids
            .iter()
            .filter(|kid| is_run(kid.local(paragraph)))
            .collect();
        match (run_nodes.first(), run_nodes.last()) {
            (Some(first), Some(last)) => {
                let replaced = first.span.start..last.span.end;
                check_replaceable(paragraph, &physical, &kids, &replaced)?;
                splices.replace(replaced, runs);
            },
            _ => {
                // After pPr if present, else at the start; before endParaRPr.
                let at = child(paragraph, &kids, b"pPr").map_or_else(
                    || {
                        if node.empty {
                            node.open_end
                        } else {
                            node.open_end
                        }
                    },
                    |ppr| ppr.span.end,
                );
                if node.empty {
                    return expand_and_insert(paragraph, &node, &splices, runs);
                }
                splices.insert(at, runs);
            },
        }
    } else if properties.has_run_properties() {
        let runs: Vec<_> = kids
            .iter()
            .filter(|kid| is_run(kid.local(paragraph)))
            .collect();
        if runs.is_empty()
            && let Some(mark_properties) = properties.mark_properties()
        {
            let name = qualified(&prefix, "endParaRPr");
            let empty = [b"<", name.as_slice(), b"/>"].concat();
            let mark = child(paragraph, &kids, b"endParaRPr");
            let before = mark.map_or(empty.as_slice(), |m| &paragraph[m.span.clone()]);
            let after = rewrite_scoped_rpr(before, &prefix, &mark_properties, scope)?;
            if before != after {
                if let Some(mark) = mark {
                    splices.replace(mark.span.clone(), after);
                } else {
                    splices.insert(node.close_start, after);
                }
            }
        } else {
            let mut changed = false;
            for kid in runs {
                let run = &paragraph[kid.span.clone()];
                let replaced = rewrite_scoped_run(run, properties, None, scope)?;
                changed |= run != replaced;
                splices.replace(kid.span.clone(), replaced);
            }
            if changed {
                format_mark(paragraph, &kids, properties, scope, &mut splices);
            }
        }
    }
    if node.empty && !splices.0.is_empty() {
        return expand_and_insert(paragraph, &node, &splices, Vec::new());
    }
    splices.apply(paragraph)
}

/// Refuse to write the run template `template` `copies` times when its
/// markup holds an extension, an identity or other content that may occur
/// only once, as a split refuses to repeat it. Returns the ranges of the
/// comments and processing instructions only the first copy keeps.
fn repeatable_template(
    template: &[u8],
    scope: Option<&NamespaceResolver>,
    prefix: &[u8],
    copies: usize,
) -> Result<Vec<Range<usize>>> {
    if copies < 2 || template.is_empty() {
        return Ok(Vec::new());
    }
    let node = root(template)?;
    guard::repeatable(template, &node, scope, prefix, true).map_err(|_| {
        Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "set_text_properties",
            "text with several lines repeats the formatting of the replaced run, which \
                 holds an extension, an identity or other content that may occur only once",
        )
    })
}

const DML_NAMESPACE: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML_NAMESPACE: &str = "http://purl.oclc.org/ooxml/drawingml/main";

/// The lines of replacement text, each without the one carriage return
/// that may end it. Counting copies and writing runs read the same lines.
fn text_lines(text: &str) -> impl Iterator<Item = &str> {
    text.split('\n')
        .map(|line| line.strip_suffix('\r').unwrap_or(line))
}

/// The paragraph properties and end-of-paragraph mark for every new
/// paragraph after the first: refused when they hold an identity, which
/// may occur once, and without the comments and processing instructions
/// the first copy keeps.
fn repeated_paragraph_template(ppr: &[u8], end: &[u8]) -> Result<(Vec<u8>, Vec<u8>)> {
    let mut out = Vec::with_capacity(2);
    for template in [ppr, end] {
        if expanded::holds_identity(template)? {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_text_properties",
                "text with several lines repeats paragraph properties that hold an identity, \
                 which may occur only once",
            ));
        }
        out.push(expanded::without(
            template,
            &expanded::markup_notes(template)?,
        ));
    }
    let end = out.pop().unwrap_or_default();
    let ppr = out.pop().unwrap_or_default();
    Ok((ppr, end))
}

/// Expand a self-closing parent before inserting new children.
fn expand_and_insert(
    element: &[u8],
    node: &Node,
    splices: &Splices,
    runs: Vec<u8>,
) -> Result<Vec<u8>> {
    // Pending splices of an empty paragraph can only touch its start tag
    // (a pPr insertion at open_end); rebuild them in order.
    let mut output = element[..element.len() - 2].to_vec();
    output.push(b'>');
    for (_, bytes) in &splices.0 {
        output.extend_from_slice(bytes);
    }
    output.extend_from_slice(&runs);
    output.extend_from_slice(b"</");
    output.extend_from_slice(node.qname(element));
    output.push(b'>');
    Ok(output)
}

/// Apply `properties` to selected paragraphs of a text body element.
fn rewrite_body(
    body: &[u8],
    paragraph: Option<usize>,
    run: Option<usize>,
    span: Option<Range<usize>>,
    properties: &TextProperties<'_>,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(body)?;
    let physical = children(body, &node)?;
    let scope = child_scope(body, &node, inherited)?;
    let mut kids = guard::filter_scoped(
        body,
        &node,
        &physical,
        scope.as_deref(),
        guard::Namespace::Drawing,
        guard::Consumed::All,
    )?;
    if paragraph.is_none()
        && properties.text.is_none()
        && (properties.has_run_properties() || properties.has_paragraph_properties())
    {
        // Every paragraph, including one whose binding only decodes to
        // DrawingML, as a reader that decodes it sees the body.
        kids = guard::with_decoded_scoped(
            body,
            &physical,
            kids,
            scope.as_deref(),
            guard::Namespace::Drawing,
            Some(&[b"p"]),
        )?;
    }
    let paragraphs: Vec<&Node> = kids.iter().filter(|kid| kid.local(body) == b"p").collect();
    let mut splices = Splices::new();
    match paragraph {
        Some(index) => {
            let target = paragraphs.get(index).ok_or(Error::IndexOutOfBounds {
                index,
                len: paragraphs.len(),
            })?;
            let replaced = rewrite_scoped_paragraph(
                &body[target.span.clone()],
                run,
                span,
                properties,
                scope.as_deref(),
            )?;
            splices.replace(target.span.clone(), replaced);
        },
        None => {
            let broadcast = TextProperties {
                broadcast: true,
                ..*properties
            };
            for target in paragraphs {
                let replaced = rewrite_scoped_paragraph(
                    &body[target.span.clone()],
                    None,
                    None,
                    &broadcast,
                    scope.as_deref(),
                )?;
                splices.replace(target.span.clone(), replaced);
            }
        },
    }
    if properties.frame != TextFrameFormat::default() {
        let node = child(body, &kids, b"bodyPr")
            .ok_or_else(|| invalid("the selected text body has no bodyPr"))?;
        let before = &body[node.span.clone()];
        let after = body_format::rewrite(
            before,
            &properties.frame,
            properties.strict,
            scope.as_deref(),
        )?;
        if after != before {
            splices.replace(node.span.clone(), after);
        }
    }
    splices.apply(body)
}

fn sppr_rank(local: &[u8]) -> u8 {
    match local {
        b"xfrm" => 0,
        b"custGeom" | b"prstGeom" => 1,
        b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill" => 2,
        b"ln" => 3,
        b"effectLst" | b"effectDag" => 4,
        b"scene3d" => 5,
        b"sp3d" => 6,
        _ => 7,
    }
}

/// A new DrawingML sibling must carry namespace declarations which were local
/// to its template. Bind an explicit prefix if the parent has no template.
struct DrawingSibling<'a> {
    prefix: &'a [u8],
    template_tag: &'a [u8],
}

impl<'a> DrawingSibling<'a> {
    fn new(xml: &'a [u8], template: Option<&Node>, strict: bool) -> Self {
        if let Some(node) = template {
            Self {
                prefix: node.prefix(xml),
                template_tag: &xml[node.span.start..node.open_end],
            }
        } else {
            Self {
                prefix: b"a",
                template_tag: if strict {
                    br#"<a:spPr xmlns:a="http://purl.oclc.org/ooxml/drawingml/main"/>"#
                } else {
                    br#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>"#
                },
            }
        }
    }

    fn bind(&self, child: Vec<u8>) -> Result<Vec<u8>> {
        inherit_declarations(self.template_tag, child)
    }
}

/// Retain the namespace scope when moving a fragment out of its parent.
/// Declarations on the fragment itself take precedence.
fn inherit_declarations(from: &[u8], mut fragment: Vec<u8>) -> Result<Vec<u8>> {
    if !from.windows(5).any(|w| w == b"xmlns") {
        return Ok(fragment);
    }
    let mut inherited = Reader::from_reader(from);
    let mut target = Reader::from_reader(fragment.as_slice());
    let (Event::Start(parent) | Event::Empty(parent)) = inherited
        .read_event()
        .map_err(|_| invalid("invalid namespace scope"))?
    else {
        return Err(invalid("missing namespace scope"));
    };
    let (Event::Start(tag) | Event::Empty(tag)) = target
        .read_event()
        .map_err(|_| invalid("invalid XML fragment"))?
    else {
        return Err(invalid("missing fragment root"));
    };
    let mut additions = Vec::new();
    for attr in parent.checked_attributes() {
        let attr = attr.map_err(|_| invalid("invalid namespace declaration"))?;
        let key = attr.key.as_ref();
        if (key == b"xmlns" || key.starts_with(b"xmlns:"))
            && tag
                .try_get_attribute(key)
                .map_err(|_| invalid("invalid fragment attributes"))?
                .is_none()
        {
            // The declaration keeps its lexical spelling: navigation
            // compares bindings lexically, so a decoded character reference
            // would make the moved fragment's children visible.
            let raw = attr.value.as_ref();
            let quote = if raw.contains(&b'"') { b'\'' } else { b'"' };
            additions.push(b' ');
            additions.extend_from_slice(key);
            additions.push(b'=');
            additions.push(quote);
            additions.extend_from_slice(raw);
            additions.push(quote);
        }
    }
    let at = 1 + tag.name().as_ref().len();
    fragment.splice(at..at, additions);
    Ok(fragment)
}

/// Rewrite a shape's `p:spPr` for fill and preset-geometry assignments.
fn rewrite_sppr(
    shape: &[u8],
    kids: &[Node],
    properties: &TextProperties<'_>,
    splices: &mut Splices,
    inherited: &NamespaceResolver,
) -> Result<()> {
    let sppr = child(shape, kids, b"spPr")
        .or_else(|| child(shape, kids, b"grpSpPr"))
        .ok_or(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "the shape has no shape properties",
        ))?;
    let sppr_kids = drawing_children(shape, sppr, Some(inherited))?;
    let scope = element_scope(shape, sppr, inherited)?;
    let sibling = DrawingSibling::new(shape, sppr_kids.first(), properties.strict);
    let prefix = sibling.prefix;
    let mut changes = Vec::new();
    drawing_format::shape_properties(
        shape,
        &sppr_kids,
        &sibling,
        &properties.drawing,
        properties.strict,
        &mut changes,
        &scope,
    )?;
    if properties.geometry.is_some() || properties.adjustments.is_some() {
        let current = child(shape, &sppr_kids, b"prstGeom")
            .map(|geometry| element_attribute(&shape[geometry.span.clone()], b"prst"))
            .transpose()?
            .flatten();
        let custom = child(shape, &sppr_kids, b"custGeom").is_some();
        if let Some(guides) = properties.adjustments {
            // ECMA-376 Part 1 §20.1.9.18 (prstGeom). The adjustment list
            // here belongs to the preset and replaces all its previous guides.
            let preset = properties
                .geometry
                .or_else(|| current.as_deref()?.parse().ok())
                .ok_or_else(|| {
                    invalid_property_value("adjustment guides require a preset geometry")
                })?;
            if guides.iter().any(|g| !preset.accepts_adjustment(&g.name)) {
                return Err(invalid_property_value(
                    "unknown adjustment for the shape preset",
                ));
            }
            let guides = preset_adjustments(guides)?;
            let mut bytes = format!(
                r#"<a:prstGeom prst="{}">{guides}</a:prstGeom>"#,
                preset.token()
            )
            .into_bytes();
            let (ns, _) = scope.resolve_element(quick_xml::name::QName(b"a:prstGeom"));
            if !super::geometry::is_dml(&ns) {
                bytes = DrawingSibling::new(shape, None, properties.strict).bind(bytes)?;
            }
            changes.push(ChildChange {
                rank: 1,
                bytes: Some(bytes),
            });
        } else if let Some(preset) = properties.geometry
            && (custom || current.as_deref() != Some(preset.token()))
        {
            let name = qualified(prefix, "prstGeom");
            let list = qualified(prefix, "avLst");
            let mut bytes = Vec::with_capacity(48 + preset.token().len());
            bytes.push(b'<');
            bytes.extend_from_slice(&name);
            bytes.extend_from_slice(b" prst=\"");
            bytes.extend_from_slice(preset.token().as_bytes());
            bytes.extend_from_slice(b"\"><");
            bytes.extend_from_slice(&list);
            bytes.extend_from_slice(b"/></");
            bytes.extend_from_slice(&name);
            bytes.push(b'>');
            changes.push(ChildChange {
                rank: 1,
                bytes: Some(sibling.bind(bytes)?),
            });
        }
    }
    if let Some(fill) = properties.shape_fill {
        changes.push(ChildChange {
            rank: 2,
            bytes: fill
                .map(|fill| {
                    sibling.bind(match fill {
                        ShapeFill::Solid(color) => srgb_fill(prefix, color),
                        ShapeFill::Rgba(color, alpha) => {
                            rgb_element(prefix, "solidFill", color, Some(alpha))
                        },
                        ShapeFill::None => {
                            let mut bytes = b"<".to_vec();
                            bytes.extend_from_slice(&qualified(prefix, "noFill"));
                            bytes.extend_from_slice(b"/>");
                            bytes
                        },
                    })
                })
                .transpose()?,
        });
    }
    if changes.is_empty() && properties.style.is_none() && properties.picture.is_none() {
        return Ok(());
    }
    let element = &shape[sppr.span.clone()];
    let filled = properties
        .picture
        .map(|picture| {
            let bind = |fill| sibling.bind(fill);
            picture.apply(
                element,
                (prefix, sppr_rank),
                &bind,
                inherited,
                properties.strict,
            )
        })
        .transpose()?;
    let mut rewritten = rewrite_scoped_properties(
        filled.as_deref().unwrap_or(element),
        &[],
        &changes,
        sppr_rank,
        Some(inherited),
    )?;
    if let Some(style) = properties.style {
        rewritten = style.apply(&rewritten, inherited, properties.strict)?;
    }
    if rewritten != element {
        splices.replace(sppr.span.clone(), rewritten);
    }
    Ok(())
}

/// Rewrite a `p:sp` element for a shape, paragraph or run target.
fn rewrite_shape(
    shape: &[u8],
    target: TextTarget,
    properties: &TextProperties<'_>,
    inherited: &NamespaceResolver,
) -> Result<Vec<u8>> {
    let node = root(shape)?;
    let kids = shape_children(shape, &node, inherited)?;
    let scope = element_scope(shape, &node, inherited)?;
    let mut splices = Splices::new();
    if properties.drawing.crop.iter().any(Option::is_some) {
        drawing_format::crop(
            shape,
            &kids,
            &properties.drawing.crop,
            properties.strict,
            &mut splices,
            &scope,
        )?;
    }
    let drawing = &properties.drawing;
    if drawing.opacity.is_some()
        || drawing.brightness.is_some()
        || drawing.contrast.is_some()
        || drawing.compression.is_some()
    {
        drawing_format::image(
            shape,
            &kids,
            drawing,
            properties.strict,
            &mut splices,
            &scope,
        )?;
    }
    if properties.geometry.is_some()
        || properties.adjustments.is_some()
        || properties.shape_fill.is_some()
        || properties.style.is_some()
        || properties.picture.is_some()
        || drawing.has_shape_properties()
    {
        rewrite_sppr(shape, &kids, properties, &mut splices, &scope)?;
    }
    if !properties.has_body_properties() {
        return splices.apply(shape);
    }
    let body = child(shape, &kids, b"txBody").ok_or(Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "set_text_properties",
        "the shape has no text body",
    ))?;
    let (paragraph, run, span) = match target {
        TextTarget::Shape { .. } => (None, None, None),
        TextTarget::Paragraph { paragraph, .. } => (Some(paragraph.get()), None, None),
        TextTarget::Run { paragraph, run, .. } => (Some(paragraph.get()), Some(run.get()), None),
        TextTarget::RunSpan {
            paragraph,
            run,
            start,
            end,
            ..
        } => (Some(paragraph.get()), Some(run.get()), Some(start..end)),
        TextTarget::Cell { .. }
        | TextTarget::CellMerge { .. }
        | TextTarget::CellParagraph { .. }
        | TextTarget::CellRun { .. }
        | TextTarget::CellRunSpan { .. } => {
            unreachable!("cells are rewritten through their frame")
        },
    };
    let element = &shape[body.span.clone()];
    let replaced = match (target, properties.text) {
        (TextTarget::Shape { .. }, Some(text)) => {
            rewrite_body_text(element, text, properties, Some(&scope))?
        },
        _ => rewrite_body(element, paragraph, run, span, properties, Some(&scope))?,
    };
    splices.replace(body.span.clone(), replaced);
    splices.apply(shape)
}

// ---------------------------------------------------------------------------
// Table cells
// ---------------------------------------------------------------------------

/// A shape's `a:p` elements, located once, and the paragraphs a batch has
/// rewritten so far.
struct ShapeParagraphs {
    scope: NamespaceResolver,
    /// Number of leading paragraph positions that agree with navigation.
    shared_prefix: usize,
    /// The paragraph spans in the shape element.
    spans: Vec<Range<usize>>,
    /// Use the admitted ranges until the final splice.
    rewritten: std::collections::HashMap<Range<usize>, Vec<u8>>,
}

impl ShapeParagraphs {
    fn locate(shape: &[u8], inherited: &NamespaceResolver) -> Result<Self> {
        let node = root(shape)?;
        let kids = children(shape, &node)?;
        let body = child(shape, &kids, b"txBody").ok_or(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "the shape has no text body",
        ))?;
        let shape_scope = element_scope(shape, &node, inherited)?;
        let scope = element_scope(shape, body, &shape_scope)?;
        // A binding that only decodes to the expected namespace still names
        // it: a decoding reader counts those paragraphs in the same order.
        let mut agrees =
            (guard::member(shape, body, &shape_scope, guard::Namespace::Presentation)?
                || guard::decoded_member(
                    shape,
                    body,
                    &shape_scope,
                    guard::Namespace::Presentation,
                )?)
                && kids.iter().filter(|n| n.local(shape) == b"txBody").count() == 1;
        let mut spans = Vec::new();
        let mut shared_prefix = 0;
        for kid in children(shape, body)?
            .into_iter()
            .filter(|kid| kid.local(shape) == b"p")
        {
            agrees = agrees
                && (guard::member(shape, &kid, &scope, guard::Namespace::Drawing)?
                    || guard::decoded_member(shape, &kid, &scope, guard::Namespace::Drawing)?);
            if agrees {
                shared_prefix += 1;
            }
            spans.push(kid.span);
        }
        Ok(Self {
            scope,
            shared_prefix,
            spans,
            rewritten: std::collections::HashMap::new(),
        })
    }

    /// The current bytes of the paragraph at `index`.
    fn paragraph<'a>(&'a self, shape: &'a [u8], index: usize) -> Result<(Range<usize>, &'a [u8])> {
        let span = self.spans.get(index).ok_or(Error::IndexOutOfBounds {
            index,
            len: self.spans.len(),
        })?;
        Ok((
            span.clone(),
            self.rewritten
                .get(span)
                .map_or(&shape[span.clone()], Vec::as_slice),
        ))
    }

    /// The shape with every rewritten paragraph spliced in.
    fn splice(&self, shape: &[u8]) -> Result<Vec<u8>> {
        let mut splices = Splices::new();
        for (span, bytes) in &self.rewritten {
            splices.replace(span.clone(), bytes.clone());
        }
        splices.apply(shape)
    }
}

/// A table frame's `a:tc` elements, located once, and the cells a batch has
/// rewritten so far.
struct TableCells {
    /// The cell spans in the frame, by row and position in the row.
    index: crate::table::columns::CellIndex,
    /// Physical spans stay stable until the whole frame is spliced.
    rewritten: std::collections::HashMap<Range<usize>, Vec<u8>>,
}

struct SelectedCell<'a> {
    span: Range<usize>,
    xml: &'a [u8],
    scope: std::borrow::Cow<'a, NamespaceResolver>,
}

impl TableCells {
    fn locate(xml: &[u8], frame: Range<usize>) -> Result<Self> {
        crate::namespace::positions::check(
            xml,
            frame.clone(),
            crate::namespace::positions::Selection::Cells,
            "edit_cell",
        )?;
        let index = crate::table::columns::cell_index(xml, frame)?;
        Ok(Self {
            index,
            rewritten: std::collections::HashMap::new(),
        })
    }

    /// The current bytes of the cell at `row`, `column`.
    fn cell<'a>(&'a self, frame: &'a [u8], row: usize, column: usize) -> Result<SelectedCell<'a>> {
        let selected = self.index.rows.get(row).ok_or(Error::IndexOutOfBounds {
            index: row,
            len: self.index.rows.len(),
        })?;
        let span = selected.cells.get(column).ok_or(Error::IndexOutOfBounds {
            index: column,
            len: selected.cells.len(),
        })?;
        Ok(SelectedCell {
            span: span.clone(),
            xml: self
                .rewritten
                .get(span)
                .map_or(&frame[span.clone()], Vec::as_slice),
            scope: self.index.row_scope(frame, selected)?,
        })
    }

    fn merge(
        &mut self,
        frame: &[u8],
        row: usize,
        column: usize,
        columns: u16,
        rows: u16,
    ) -> Result<bool> {
        if columns == 0 || rows == 0 {
            return Err(invalid_property_value("invalid table merge dimensions"));
        }
        let mut changed = false;
        let width = columns.to_string();
        let height = rows.to_string();
        let refused = |vertical, reason| {
            Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                if vertical {
                    "merge_table_rows"
                } else {
                    "merge_table_columns"
                },
                reason,
            )
        };
        for y in 0..usize::from(rows) {
            let Some(target) = self.index.rows.get(row.saturating_add(y)) else {
                return Err(refused(true, "the merge extends past the last table row"));
            };
            for x in 0..usize::from(columns) {
                let Some(span) = target.cells.get(column.saturating_add(x)) else {
                    return Err(refused(
                        false,
                        "the merge extends past the last table column",
                    ));
                };
                let cell = self
                    .rewritten
                    .get(span)
                    .map_or(&frame[span.clone()], Vec::as_slice);
                let old = cell_merge(cell, true)?;
                if old.h_merge == (x > 0)
                    && old.v_merge == (y > 0)
                    && old.grid_span == if x == 0 { u32::from(columns) } else { 1 }
                    && old.row_span == if y == 0 { u32::from(rows) } else { 1 }
                {
                    continue;
                }
                if old.h_merge || old.v_merge || old.grid_span != 1 || old.row_span != 1 {
                    return Err(refused(
                        y > 0 || (x == 0 && old.grid_span == u32::from(columns)),
                        "the requested merge overlaps an existing merge, which cannot be resized or removed",
                    ));
                }
                changed = true;
                // A rectangle repeats gridSpan down its left edge and rowSpan
                // across its top edge. Interior cells continue in both axes.
                let mut attrs: Vec<AttributeEdit<'_>> = Vec::new();
                if x > 0 {
                    attrs.push((b"hMerge", Some(b"1")));
                } else if columns > 1 {
                    attrs.push((b"gridSpan", Some(width.as_bytes())));
                }
                if y > 0 {
                    attrs.push((b"vMerge", Some(b"1")));
                } else if rows > 1 {
                    attrs.push((b"rowSpan", Some(height.as_bytes())));
                }
                let rewritten = rewrite_properties(cell, &attrs, &[], tcpr_rank)?;
                self.rewritten.insert(span.clone(), rewritten);
            }
        }
        Ok(changed)
    }

    /// The frame with every rewritten cell spliced in.
    fn splice(&self, frame: &[u8]) -> Result<Vec<u8>> {
        let mut splices = Splices::new();
        for (span, bytes) in &self.rewritten {
            splices.replace(span.clone(), bytes.clone());
        }
        splices.apply(frame)
    }
}

fn rewrite_cell_frame(
    xml: &[u8],
    span: Range<usize>,
    row: usize,
    column: usize,
    rewrite: impl FnOnce(&[u8], &NamespaceResolver) -> Result<Vec<u8>>,
) -> Result<Vec<u8>> {
    let frame = &xml[span.clone()];
    let mut cells = TableCells::locate(xml, span)?;
    let cell = cells.cell(frame, row, column)?;
    let replacement = rewrite(cell.xml, cell.scope.as_ref())?;
    cells.rewritten.insert(cell.span, replacement);
    cells.splice(frame)
}

/// Rewrite one run of a cell's text body, as a shape's run is rewritten.
fn rewrite_cell_run(
    cell: &[u8],
    inherited: &NamespaceResolver,
    paragraph: usize,
    run: usize,
    span: Option<Range<usize>>,
    properties: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let node = root(cell)?;
    if node.empty {
        return Err(invalid("an empty a:tc has no runs"));
    }
    let kids = drawing_children(cell, &node, Some(inherited))?;
    let body = child(cell, &kids, b"txBody").ok_or(Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "set_text_properties",
        "the table cell has no text body",
    ))?;
    let rewritten = rewrite_body(
        &cell[body.span.clone()],
        Some(paragraph),
        Some(run),
        span,
        properties,
        Some(&element_scope(cell, &node, inherited)?),
    )?;
    let mut splices = Splices::new();
    splices.replace(body.span.clone(), rewritten);
    splices.apply(cell)
}

/// Rewrite one paragraph of a cell's text body, as a shape's paragraph is
/// rewritten.
fn rewrite_cell_paragraph(
    cell: &[u8],
    inherited: &NamespaceResolver,
    paragraph: usize,
    properties: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let node = root(cell)?;
    if node.empty {
        return Err(invalid("an empty a:tc has no paragraphs"));
    }
    let kids = drawing_children(cell, &node, Some(inherited))?;
    let body = child(cell, &kids, b"txBody").ok_or(Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "set_text_properties",
        "the table cell has no text body",
    ))?;
    let rewritten = rewrite_body(
        &cell[body.span.clone()],
        Some(paragraph),
        None,
        None,
        properties,
        Some(&element_scope(cell, &node, inherited)?),
    )?;
    let mut splices = Splices::new();
    splices.replace(body.span.clone(), rewritten);
    splices.apply(cell)
}

fn cell_merge(cell: &[u8], spans: bool) -> Result<crate::table::Merge> {
    let mut reader = Reader::from_reader(cell);
    let (Event::Start(tag) | Event::Empty(tag)) = reader
        .read_event()
        .map_err(|_| invalid("invalid table cell"))?
    else {
        return Err(invalid("missing table cell"));
    };
    crate::table::Merge::for_cell(&tag, spans)
}

fn check_cell_target(cell: &[u8], borders: bool) -> Result<()> {
    let merge = cell_merge(cell, borders)?;
    if merge.h_merge || merge.v_merge || (borders && (merge.grid_span != 1 || merge.row_span != 1))
    {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "covered cell content and borders of merged cells cannot be edited individually",
        ));
    }
    Ok(())
}

#[cfg(test)]
fn rewrite_cell(cell: &[u8], properties: &TextProperties<'_>) -> Result<Vec<u8>> {
    rewrite_scoped_cell(cell, properties, None)
}

fn rewrite_scoped_cell(
    cell: &[u8],
    properties: &TextProperties<'_>,
    scope: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let mut properties = *properties;
    let frame = std::mem::take(&mut properties.frame);
    // Wrapping belongs to txBody/bodyPr. The remaining frame fields live on tcPr.
    properties.frame.wrap = frame.wrap;
    properties.anchor = properties.anchor.or(frame.anchor);
    if let Some(insets) = frame.insets {
        properties.margins = [0, 2, 1, 3].map(|axis| Some(insets.map(|v| i64::from(v[axis]))));
    }
    let properties = &properties;
    let node = root(cell)?;
    // The cell's text body and properties are each its one child of that
    // name; one bound to DrawingML only through a reference is the one a
    // decoding reader edits, with no namesake competing.
    let kids = guard::filter_consumed(
        cell,
        &node,
        &children(cell, &node)?,
        scope,
        guard::Namespace::Drawing,
        guard::Consumed::Only(&[b"txBody", b"tcPr"]),
    )?;
    let prefix = child(cell, &kids, b"tcPr").unwrap_or(&node).prefix(cell);
    let mut splices = Splices::new();
    let body = child(cell, &kids, b"txBody");
    let formatting = properties.has_body_properties();
    if properties.text.is_some() || formatting {
        let body = body.ok_or(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedTarget,
            "set_text_properties",
            "the table cell has no text body",
        ))?;
        let element = &cell[body.span.clone()];
        let parent_scope = child_scope(cell, &node, scope)?;
        let rewritten = match properties.text {
            Some(text) => rewrite_body_text(element, text, properties, parent_scope.as_deref())?,
            None => rewrite_body(
                element,
                None,
                None,
                None,
                properties,
                parent_scope.as_deref(),
            )?,
        };
        splices.replace(body.span.clone(), rewritten);
    }
    if properties.has_cell_properties() || properties.picture.is_some() || frame.direction.is_some()
    {
        let mut changes = Vec::new();
        let tcpr = child(cell, &kids, b"tcPr");
        let cell_scope = scope
            .map(|scope| element_scope(cell, &node, scope))
            .transpose()?;
        let property_scope = tcpr
            .zip(cell_scope.as_ref())
            .map(|(tcpr, scope)| element_scope(cell, tcpr, scope))
            .transpose()?;
        if !properties.borders.is_empty() {
            let edges = match tcpr {
                Some(n) => {
                    // Only resolve the edges this edit reads. An unrelated
                    // extension can share a local name with a diagonal.
                    let mut edges = children(cell, n)?;
                    edges.retain(|kid| {
                        properties
                            .borders
                            .iter()
                            .any(|(edge, _)| edge.local().as_bytes() == kid.local(cell))
                    });
                    guard::filter_scoped(
                        cell,
                        n,
                        &edges,
                        property_scope.as_ref(),
                        guard::Namespace::Drawing,
                        guard::Consumed::All,
                    )?
                },
                None => Vec::new(),
            };
            for &(edge, border) in properties.borders {
                let bytes = if let Some(border) = border {
                    let existing =
                        child(cell, &edges, edge.local().as_bytes()).map(|n| &cell[n.span.clone()]);
                    if let Some(line) = existing
                        && crate::table::border::read_line(line, property_scope.as_ref())?
                            == Some(border)
                    {
                        continue;
                    }
                    let blank = [b"<", qualified(prefix, edge.local()).as_slice(), b"/>"].concat();
                    let current = existing.unwrap_or(&blank);
                    let mut line = DrawingFormat::default();
                    match border {
                        CellBorder::NoFill => line.line_fill = Some(ShapeFill::None),
                        CellBorder::Stroke { width, dash, color } => {
                            line.line_width = Some(width);
                            line.line_fill = Some(ShapeFill::Solid(color));
                            line.dash = Some(dash);
                        },
                        CellBorder::Translucent {
                            width,
                            dash,
                            color,
                            alpha,
                        } => {
                            line.line_width = Some(width);
                            line.line_fill = Some(ShapeFill::Rgba(color, alpha));
                            line.dash = Some(dash);
                        },
                    }
                    Some(drawing_format::rewrite_line(
                        current,
                        &line,
                        properties.strict,
                        property_scope.as_ref(),
                    )?)
                } else {
                    None
                };
                changes.push(ChildChange {
                    rank: tcpr_rank(edge.local().as_bytes()),
                    bytes,
                });
            }
        }
        if let Some(fill) = properties.fill
            && !same_cell_fill(cell, tcpr, fill, cell_scope.as_ref())?
        {
            changes.push(ChildChange {
                rank: 7,
                bytes: fill
                    .map(|fill| cell_fill(prefix, fill, properties.strict))
                    .transpose()?,
            });
        }
        let margins: Vec<Option<String>> = properties
            .margins
            .iter()
            .map(|margin| margin.flatten().map(|value| value.to_string()))
            .collect();
        let mut attributes: Vec<(&[u8], Option<&[u8]>)> = Vec::new();
        for (index, margin) in CellMargin::ALL.into_iter().enumerate() {
            if let Some(requested) = properties.margins[index] {
                if let (Some(tcpr), Some(emu)) = (tcpr, requested)
                    && let Some(old) =
                        element_attribute(&cell[tcpr.span.clone()], margin.attribute())?
                    && litchi_drawingml::coordinate::Coordinate::parse_emu(&old).ok() == Some(emu)
                {
                    continue;
                }
                attributes.push((
                    margin.attribute(),
                    margins[index].as_deref().map(str::as_bytes),
                ));
            }
        }
        if let Some(direction) = frame.direction {
            attributes.push((b"vert", direction.map(|v| v.token().as_bytes())));
        }
        if let Some(anchor) = properties.anchor {
            attributes.push((b"anchor", anchor.map(|anchor| anchor.token().as_bytes())));
        }
        let creates = changes.iter().any(|change| change.bytes.is_some())
            || attributes.iter().any(|(_, value)| value.is_some())
            || properties.cell_style.is_some_and(|style| {
                style.bevel.flatten().is_some() || style.opacity.flatten().is_some()
            })
            || properties
                .picture
                .is_some_and(|picture| !matches!(picture.image, Some(FillImage::Remove)));
        match child(cell, &kids, b"tcPr") {
            Some(tcpr) => {
                let element = &cell[tcpr.span.clone()];
                let filled = properties
                    .picture
                    .zip(cell_scope.as_ref())
                    .map(|(picture, scope)| {
                        picture.apply(element, (prefix, tcpr_rank), &Ok, scope, properties.strict)
                    })
                    .transpose()?;
                let rewritten = rewrite_scoped_properties(
                    filled.as_deref().unwrap_or(element),
                    &attributes,
                    &changes,
                    tcpr_rank,
                    cell_scope.as_ref(),
                )?;
                let rewritten = match properties.cell_style.zip(cell_scope.as_ref()) {
                    Some((style, scope)) => {
                        style.apply(rewritten, prefix, scope, properties.strict)?
                    },
                    None => rewritten,
                };
                splices.replace(tcpr.span.clone(), rewritten);
            },
            None if creates => {
                let mut empty = b"<".to_vec();
                empty.extend_from_slice(&qualified(prefix, "tcPr"));
                empty.extend_from_slice(b"/>");
                if let Some((picture, scope)) = properties.picture.zip(cell_scope.as_ref()) {
                    empty = picture.apply(
                        &empty,
                        (prefix, tcpr_rank),
                        &Ok,
                        scope,
                        properties.strict,
                    )?;
                }
                let mut created = rewrite_properties(&empty, &attributes, &changes, tcpr_rank)?;
                if let Some((style, scope)) = properties.cell_style.zip(cell_scope.as_ref()) {
                    created = style.apply(created, prefix, scope, properties.strict)?;
                }
                if node.empty {
                    return expand_and_insert(cell, &node, &splices, created);
                }
                // tcPr follows txBody and precedes extLst.
                let at =
                    child(cell, &kids, b"extLst").map_or(node.close_start, |ext| ext.span.start);
                splices.insert(at, created);
            },
            None => {},
        }
    }
    splices.apply(cell)
}

/// Replace a text body's paragraphs with one paragraph per line, keeping the
/// first paragraph's `a:pPr`, its first run's `a:rPr` and its
/// `a:endParaRPr`.
fn rewrite_body_text(
    body: &[u8],
    text: &str,
    properties: &TextProperties<'_>,
    inherited: Option<&NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(body)?;
    let physical = children(body, &node)?;
    let plain = plain_text(properties);
    let lexical = if plain {
        // Unformatted text replaces the paragraphs; the frame properties
        // and the other children stay as they are.
        guard::filter_consumed(
            body,
            &node,
            &physical,
            inherited,
            guard::Namespace::Drawing,
            guard::Consumed::Only(&[]),
        )?
    } else {
        // Every property slot of the body is read; a paragraph bound
        // through a reference is added below with the other paragraphs.
        guard::filter_consumed(
            body,
            &node,
            &physical,
            inherited,
            guard::Namespace::Drawing,
            guard::Consumed::Matching(&|name: &[u8]| name != b"p"),
        )?
    };
    let scope = child_scope(body, &node, inherited)?;
    // The new text replaces every paragraph, including one whose binding
    // only decodes to DrawingML: a reader that decodes it would otherwise
    // still show its text.
    let kids = guard::with_decoded_scoped(
        body,
        &physical,
        lexical.clone(),
        scope.as_deref(),
        guard::Namespace::Drawing,
        Some(&[b"p"]),
    )?;
    if !plain && inherited.is_some() && physical.len() != kids.len() {
        return Err(dropped_content());
    }
    let paragraphs: Vec<&Node> = kids.iter().filter(|kid| kid.local(body) == b"p").collect();
    // The children each replaced paragraph holds, as the edit reads them:
    // its runs, including those bound through a reference, and its
    // property blocks.
    let paragraph_children = |paragraph: &[u8], local: &Node| -> Result<Vec<Node>> {
        let inner = children(paragraph, local)?;
        if plain {
            return Ok(inner);
        }
        let visible = guard::filter_consumed(
            paragraph,
            local,
            &inner,
            scope.as_deref(),
            guard::Namespace::Drawing,
            guard::Consumed::Matching(&|name: &[u8]| matches!(name, b"pPr" | b"endParaRPr")),
        )?;
        let inner_scope = child_scope(paragraph, local, scope.as_deref())?;
        guard::with_decoded_scoped(
            paragraph,
            &inner,
            visible,
            inner_scope.as_deref(),
            guard::Namespace::Drawing,
            None,
        )
    };
    if let (Some(first), Some(last)) = (paragraphs.first(), paragraphs.last()) {
        let replaced = first.span.start..last.span.end;
        // Only visible paragraphs may be discarded.
        check_paragraphs_replaceable(body, &physical, &kids, &replaced)?;
        for kid in paragraphs.iter() {
            let paragraph = &body[kid.span.clone()];
            let local = root(paragraph)?;
            let inner = children(paragraph, &local)?;
            let all = 0..paragraph.len();
            if plain {
                // Unformatted text discards runs and properties by name.
                check_replaceable(paragraph, &inner, &inner, &all)?;
            } else {
                // Every discarded child resolves in its document scope: a
                // run or property bound through a reference is discarded
                // with the paragraph, other foreign content refuses it.
                let visible = paragraph_children(paragraph, &local)?;
                check_replaceable(paragraph, &inner, &visible, &all)?;
            }
        }
    }
    // New paragraphs take the prefix of a paragraph lexical navigation sees:
    // one bound only through a reference would hide them from such readers.
    let template = lexical
        .iter()
        .find(|kid| kid.local(body) == b"p")
        .or_else(|| child(body, &kids, b"bodyPr"));
    let sibling = DrawingSibling::new(body, template, properties.strict);
    let prefix = sibling.prefix;
    let p = qualified(prefix, "p");
    // The scope of the body's content, and of a new paragraph's: the
    // templates move into that paragraph and keep their expanded names.
    let body_scope = match scope.as_deref() {
        Some(scope) => scope.clone(),
        None => expanded::inside(
            &body[node.span.start..node.open_end],
            &NamespaceResolver::default(),
        )?,
    };
    let shell = sibling.bind([b"<", p.as_slice(), b"></", p.as_slice(), b">"].concat())?;
    let open_end = expanded::start_tag_end(&shell)?;
    let new_scope = expanded::inside(&shell[..open_end], &body_scope)?;
    let (ppr, rpr, end, source) = match paragraphs.first() {
        Some(first) => {
            let paragraph = &body[first.span.clone()];
            let local = root(paragraph)?;
            let inner_scope = child_scope(paragraph, &local, scope.as_deref())?;
            let first_kids = if plain {
                let inner = children(paragraph, &local)?;
                named_template(paragraph, &inner, b"pPr")?;
                named_template(paragraph, &inner, b"endParaRPr")?;
                inner
            } else {
                paragraph_children(paragraph, &local)?
            };
            let ppr = match child(paragraph, &first_kids, b"pPr") {
                Some(ppr) => paragraph[ppr.span.clone()].to_vec(),
                None => Vec::new(),
            };
            let rpr = first_run_properties(paragraph, &first_kids, inner_scope.as_deref(), plain)?;
            let end = match child(paragraph, &first_kids, b"endParaRPr") {
                Some(end) => paragraph[end.span.clone()].to_vec(),
                None => Vec::new(),
            };
            let source =
                expanded::inside(&paragraph[local.span.start..local.open_end], &body_scope)?;
            (ppr, rpr, end, source)
        },
        None => (Vec::new(), Vec::new(), Vec::new(), body_scope.clone()),
    };
    // The templates move out of their paragraph into a new one, which may
    // bind their prefixes differently: each declares what it needs.
    const OPERATION: &str = "set_text_properties";
    let moved_ppr = expanded::relocate(&ppr, &source, &new_scope, OPERATION)?;
    let moved_rpr = expanded::relocate(&rpr, &source, &new_scope, OPERATION)?;
    let moved_end = expanded::relocate(&end, &source, &new_scope, OPERATION)?;
    let lines: Vec<&str> = text_lines(text).collect();
    let copies = lines.iter().filter(|line| !line.is_empty()).count();
    let run_notes = repeatable_template(&moved_rpr, scope.as_deref(), prefix, copies)?;
    let later_rpr = expanded::without(&moved_rpr, &run_notes);
    let (later_ppr, later_end) = if lines.len() > 1 {
        repeated_paragraph_template(&moved_ppr, &moved_end)?
    } else {
        (moved_ppr.clone(), moved_end.clone())
    };
    let drawing = |name: &expanded::Name| {
        name.in_space(DML_NAMESPACE.as_bytes()) || name.in_space(STRICT_DML_NAMESPACE.as_bytes())
    };
    let sources: [(&[u8], &NamespaceResolver); 3] =
        [(&ppr, &source), (&rpr, &source), (&end, &source)];
    let mut generated = Vec::new();
    let mut first_run = true;
    for (index, line) in lines.iter().enumerate() {
        let (ppr, end) = if index == 0 {
            (&moved_ppr, &moved_end)
        } else {
            (&later_ppr, &later_end)
        };
        let mut paragraph = shell[..open_end].to_vec();
        paragraph.extend_from_slice(ppr);
        if !line.is_empty() {
            let rpr = if first_run { &moved_rpr } else { &later_rpr };
            first_run = false;
            paragraph.extend_from_slice(&new_run(prefix, rpr, line)?);
        }
        paragraph.extend_from_slice(end);
        paragraph.extend_from_slice(&shell[open_end..]);
        let paragraph = if properties.has_run_properties() || properties.has_paragraph_properties()
        {
            let formatting = TextProperties {
                text: None,
                fill: None,
                anchor: None,
                margins: [None; 4],
                ..*properties
            };
            rewrite_scoped_paragraph(&paragraph, None, None, &formatting, scope.as_deref())?
        } else {
            paragraph
        };
        generated.extend_from_slice(&paragraph);
    }
    // The written paragraphs are read again: their names other than
    // DrawingML's are those of the templates they hold, in the same
    // namespaces.
    let written = if first_run {
        &sources[..1]
    } else {
        &sources[..2]
    };
    let mut kept: Vec<(&[u8], &NamespaceResolver)> = written.to_vec();
    kept.push(sources[2]);
    expanded::keeps_sources(&generated, &body_scope, &kept, &drawing, OPERATION)?;
    let mut splices = Splices::new();
    match (paragraphs.first(), paragraphs.last()) {
        (Some(first), Some(last)) => splices.replace(first.span.start..last.span.end, generated),
        _ => {
            if node.empty {
                return Err(invalid("an empty cell text body cannot take paragraphs"));
            }
            splices.insert(node.close_start, generated);
        },
    }
    if properties.frame != TextFrameFormat::default() {
        let node = child(body, &kids, b"bodyPr")
            .ok_or_else(|| invalid("the selected text body has no bodyPr"))?;
        let before = &body[node.span.clone()];
        let after = body_format::rewrite(
            before,
            &properties.frame,
            properties.strict,
            scope.as_deref(),
        )?;
        if after != before {
            splices.replace(node.span.clone(), after);
        }
    }
    splices.apply(body)
}

#[path = "text_structure.rs"]
mod structure;
pub use structure::TextBody;
pub(crate) use structure::{Change as TextChange, stage_text_structure_with_limits};

#[path = "xml/paragraphs.rs"]
pub(super) mod paragraphs;

/// Change the direct table-style reference after its table properties exist.
pub(super) fn table_style(
    frame: &[u8],
    style: Option<&str>,
    scope: &NamespaceResolver,
) -> Result<Vec<u8>> {
    let props = root(frame)?;
    let kids = drawing_children(frame, &props, Some(scope))?;
    if child(frame, &kids, b"tableStyle").is_some() {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "set_table_properties",
            "the table defines an inline style",
        ));
    }
    let element = &frame[props.span.clone()];
    let prefix = props.prefix(frame);
    let name = qualified(prefix, "tableStyleId");
    // The GUID grammar excludes markup characters.
    let value = style.map(|id| {
        [
            b"<",
            name.as_slice(),
            b">",
            id.as_bytes(),
            b"</",
            name.as_slice(),
            b">",
        ]
        .concat()
    });
    let changed = rewrite_scoped_properties(
        element,
        &[],
        &[ChildChange {
            rank: 2,
            bytes: value,
        }],
        |name| match name {
            b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill" => 0,
            b"effectLst" | b"effectDag" => 1,
            b"tableStyleId" => 2,
            _ => 3,
        },
        Some(scope),
    )?;
    let mut splices = Splices::new();
    splices.replace(props.span, changed);
    splices.apply(frame)
}

#[cfg(test)]
mod property_rewrite_tests {
    use super::{CharacterFormat, TextProperties};

    #[test]
    fn empty_cell_can_acquire_cell_properties() {
        let props = TextProperties::default()
            .with_cell_anchor(Some(litchi_drawingml::text::Anchor::Bottom));
        let empty = br#"<d:tc xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main"/>"#;
        let expanded = br#"<d:tc xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main"><d:tcPr anchor="b"/></d:tc>"#;
        assert_eq!(super::rewrite_cell(empty, &props).unwrap(), expanded);
        assert_eq!(
            super::rewrite_cell(empty, &TextProperties::default().with_cell_anchor(None)).unwrap(),
            empty
        );
        let error =
            super::rewrite_cell(empty, &TextProperties::default().with_text("value")).unwrap_err();
        assert_eq!(
            error.refusal().unwrap().kind(),
            litchi_core::edit::RefusalKind::UnsupportedTarget
        );
    }

    #[test]
    fn cell_admission_decodes_merge_flags_and_normalizes_spans() {
        for cell in [
            br#"<a:tc hMerge="&#49;"/>"#.as_slice(),
            br#"<a:tc vMerge=" tr&#117;e "/>"#,
        ] {
            let error = super::check_cell_target(cell, true).unwrap_err();
            assert_eq!(
                error.refusal().unwrap().kind(),
                litchi_core::edit::RefusalKind::UnsupportedTarget
            );
        }
        assert!(
            super::check_cell_target(br#"<a:tc gridSpan=" +0&#49; " rowSpan="01"/>"#, true).is_ok()
        );
    }

    #[test]
    fn reapplying_a_decoded_rgb_border_preserves_lexical_bytes() {
        use crate::table::{CellBorder, CellEdge};
        let cell = br#"<x:tc><x:tcPr><x:lnL w="038100"><x:solidFill><x:srgbClr val="ff0000"/></x:solidFill><x:prstDash val="solid"/></x:lnL></x:tcPr></x:tc>"#;
        let edges = [(
            CellEdge::Left,
            Some(CellBorder::Stroke {
                width: 38100,
                dash: litchi_drawingml::line::PresetDash::Solid,
                color: super::Rgb([255, 0, 0]),
            }),
        )];
        assert_eq!(
            super::rewrite_cell(cell, &TextProperties::default().with_cell_borders(&edges))
                .unwrap(),
            cell
        );
    }

    #[test]
    fn empty_fields_take_the_replacement_text_even_without_new_formatting() {
        let field = br#"<d:fld id="{00000000-0000-0000-0000-000000000001}"/>"#;
        let expected =
            br#"<d:fld id="{00000000-0000-0000-0000-000000000001}"><d:t>updated</d:t></d:fld>"#;
        for props in [
            TextProperties::default(),
            TextProperties::default().with_bold(None),
        ] {
            assert_eq!(
                super::rewrite_run(field, &props, Some("updated")).unwrap(),
                expected
            );
        }
    }

    #[test]
    fn reapplying_a_typeface_preserves_its_metadata_and_spelling() {
        let rpr = br#"<d:rPr><d:latin charset='0' typeface="Arial"/></d:rPr>"#;
        let props = TextProperties::default().with_latin(Some("Arial"));
        assert_eq!(super::rewrite_rpr(rpr, b"d", &props).unwrap(), rpr);
    }

    #[test]
    fn a_new_typeface_drops_the_previous_font_metadata() {
        let rpr = br#"<a:rPr lang="ja-JP"><a:latin typeface="MS Gothic" panose="020B0609070205080204" pitchFamily="49" charset="-128"/><a:ea typeface="MS Gothic" panose="020B0609070205080204" pitchFamily="49" charset="-128"/></a:rPr>"#;
        let properties = TextProperties::default()
            .with_latin(Some("Arial"))
            .with_character_format(CharacterFormat {
                east_asian: Some(Some("Noto Sans CJK JP")),
                ..CharacterFormat::default()
            });
        let rewritten = super::rewrite_rpr(rpr, b"a", &properties).unwrap();
        let text = std::str::from_utf8(&rewritten).unwrap();
        assert!(text.contains(r#"<a:latin typeface="Arial"/>"#), "{text}");
        assert!(
            text.contains(r#"<a:ea typeface="Noto Sans CJK JP"/>"#),
            "{text}"
        );
        for stale in ["panose", "pitchFamily", "charset"] {
            assert!(!text.contains(stale), "{text}");
        }
    }
}
