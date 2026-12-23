//! Owned semantic objects projected from a Word drawing inventory.

use litchi_core::unit::{emu_to_pt_f64, emu_to_px_96};
use litchi_drawingml::geom::Preset;

/// The host placement of a Word drawing object.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum Anchor {
    /// The object is carried by a `wp:inline` anchor.
    Inline,
    /// The object is carried by a floating `wp:anchor` anchor.
    Floating,
}

/// The legacy `WordprocessingML` element carrying a drawing or embedded object.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum LegacyAnchorKind {
    /// An embedded or linked object carried by `w:object`.
    Object,
    /// A legacy VML or fallback picture carried by `w:pict`.
    Picture,
}

/// The checked Word 2010 identifier carried by a `DrawingML` or legacy drawing
/// anchor.
///
/// Word stores this value as eight hexadecimal ASCII digits.  The zero and
/// high-bit ranges are reserved by `[MS-DOCX]` and `[MS-ODRAWXML]`, so the
/// constructor keeps those values out of the semantic model.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct AnchorId(u32);

impl AnchorId {
    /// Construct an anchor identifier in the schema-defined range.
    #[inline]
    #[must_use]
    pub const fn new(value: u32) -> Option<Self> {
        if value != 0 && value < 0x8000_0000 {
            Some(Self(value))
        } else {
            None
        }
    }

    /// Return the numeric identifier.
    #[inline]
    #[must_use]
    pub const fn get(self) -> u32 {
        self.0
    }
}

/// A typed inventory entry for a legacy Word object or picture.
///
/// This is deliberately metadata-only. The inventory records the
/// `[MS-DOCX]` 2.2.6 `anchorId` without interpreting VML, OLE, or image
/// payloads and without attempting layout or rendering.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct LegacyAnchor {
    kind: LegacyAnchorKind,
    anchor_id: Option<AnchorId>,
}

impl LegacyAnchor {
    /// Return whether the entry came from `w:object` or `w:pict`.
    #[inline]
    #[must_use]
    pub fn kind(self) -> LegacyAnchorKind {
        self.kind
    }

    /// Return the checked Word 2010 identifier, when one was authored.
    #[inline]
    #[must_use]
    pub fn anchor_id(self) -> Option<AnchorId> {
        self.anchor_id
    }

    pub(crate) const fn from_parts(kind: LegacyAnchorKind, anchor_id: Option<AnchorId>) -> Self {
        Self { kind, anchor_id }
    }
}

/// The semantic family discovered for a drawing object.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum Kind {
    /// A `WordprocessingML` shape (`wps:wsp`).
    Shape,
    /// A shape containing a Word text-box story (`wps:txbx`).
    TextBox,
    /// An unknown or non-shape `DrawingML` object retained as inert inventory,
    /// including a group root. Group children are not flattened into this entry.
    Other,
}

/// An owned drawing object discovered inside a Word paragraph.
///
/// The object is an inventory projection, not a renderer. Unknown children,
/// unsupported `DrawingML` features, and external resources are deliberately
/// ignored by the inventory parser while the discovered object remains in
/// document order.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Object {
    pub(super) drawing_id: Option<u32>,
    /// Shape title from `wp:docPr@name`.
    name: String,
    /// Alternative text from `wp:docPr@descr`.
    description: String,
    /// Text collected from the nested Word text-box story, if present.
    text: String,
    /// Width in EMUs.
    width_emu: i64,
    /// Height in EMUs.
    height_emu: i64,
    /// Horizontal `DrawingML` offset in EMUs.
    x_emu: i64,
    /// Vertical `DrawingML` offset in EMUs.
    y_emu: i64,
    /// Closed `DrawingML` preset geometry, when a `prstGeom` was present.
    preset: Option<Preset>,
    /// The raw `prstGeom@prst` token when it names no `ST_ShapeType` preset
    /// (empty when the attribute is missing); see
    /// [`crate::leniency::DrawingDefect`].
    unknown_preset: Option<String>,
    /// Discovered semantic family.
    kind: Kind,
    /// Discovered `WordprocessingML` placement.
    anchor: Anchor,
    pub(super) position: Option<Box<super::FloatingPosition>>,
    /// Checked Word 2010 anchor identifier, when authored.
    anchor_id: Option<AnchorId>,
}

impl Object {
    /// Create a shape object with inline placement and no text-box story.
    #[inline]
    #[must_use]
    pub fn new(
        name: String,
        description: String,
        width_emu: i64,
        height_emu: i64,
        preset: Preset,
    ) -> Self {
        Self::from_inventory(
            name,
            description,
            width_emu,
            height_emu,
            0,
            0,
            Some(preset),
            Kind::Shape,
            Anchor::Inline,
            None,
            String::new(),
        )
    }

    /// Build an owned object from the streaming inventory decoder.
    pub(crate) fn from_inventory(
        name: String,
        description: String,
        width_emu: i64,
        height_emu: i64,
        x_emu: i64,
        y_emu: i64,
        preset: Option<Preset>,
        kind: Kind,
        anchor: Anchor,
        anchor_id: Option<AnchorId>,
        text: String,
    ) -> Self {
        Self {
            drawing_id: None,
            name,
            description,
            text,
            width_emu,
            height_emu,
            x_emu,
            y_emu,
            preset,
            position: None,
            unknown_preset: None,
            kind,
            anchor,
            anchor_id,
        }
    }

    /// Keep an unrecognized `prstGeom@prst` token as raw geometry.
    pub(crate) fn with_unknown_preset(mut self, token: Option<String>) -> Self {
        self.unknown_preset = token;
        self
    }

    /// The drawing identifier from `wp:docPr`, when present.
    #[must_use]
    pub fn drawing_id(&self) -> Option<u32> {
        self.drawing_id
    }

    /// The floating frame's wrap and positioning properties.
    #[must_use]
    pub fn floating_position(&self) -> Option<&super::FloatingPosition> {
        self.position.as_deref()
    }

    /// Return the shape title.
    #[inline]
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Return the alternative text.
    #[inline]
    #[must_use]
    pub fn description(&self) -> &str {
        &self.description
    }

    /// Return the text collected from the nested text-box story, with paragraph
    /// boundaries, tabs and breaks retained. Nested drawing stories are excluded.
    #[inline]
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Replace the owned text-box story text.
    #[inline]
    pub fn set_text(&mut self, text: String) {
        self.text = text;
    }

    /// Return the anchor frame width in EMUs, falling back to the drawing
    /// transform width when no frame extent was authored.
    #[inline]
    #[must_use]
    pub fn width_emu(&self) -> i64 {
        self.width_emu
    }

    /// Return the anchor frame height in EMUs, falling back to the drawing
    /// transform height when no frame extent was authored.
    #[inline]
    #[must_use]
    pub fn height_emu(&self) -> i64 {
        self.height_emu
    }

    /// Return the horizontal offset in EMUs.
    #[inline]
    #[must_use]
    pub fn x_emu(&self) -> i64 {
        self.x_emu
    }

    /// Return the vertical offset in EMUs.
    #[inline]
    #[must_use]
    pub fn y_emu(&self) -> i64 {
        self.y_emu
    }

    /// Set the `DrawingML` offset in EMUs.
    #[inline]
    pub fn set_position(&mut self, x_emu: i64, y_emu: i64) {
        self.x_emu = x_emu;
        self.y_emu = y_emu;
    }

    /// Return the width in pixels at 96 DPI.
    #[inline]
    #[must_use]
    pub fn width_px(&self) -> u32 {
        emu_to_px_96(self.width_emu)
    }

    /// Return the height in pixels at 96 DPI.
    #[inline]
    #[must_use]
    pub fn height_px(&self) -> u32 {
        emu_to_px_96(self.height_emu)
    }

    /// Return the width in points.
    #[inline]
    #[must_use]
    pub fn width_pt(&self) -> f64 {
        emu_to_pt_f64(self.width_emu)
    }

    /// Return the height in points.
    #[inline]
    #[must_use]
    pub fn height_pt(&self) -> f64 {
        emu_to_pt_f64(self.height_emu)
    }

    /// Return the closed preset geometry, when present.
    #[inline]
    #[must_use]
    pub fn preset(&self) -> Option<Preset> {
        self.preset
    }

    /// Return the raw `prstGeom@prst` token of a preset geometry that names no
    /// `ST_ShapeType` value (for example a producer's `customShape`), or the
    /// empty string when `prst` is missing.
    ///
    /// Such a shape is kept with [`preset`](Self::preset) `None`, the way
    /// LibreOffice imports it with an unknown shape type, instead of failing
    /// the paragraph's drawing inventory; the document-level
    /// [`Document::drawing_objects`](crate::Document::drawing_objects) records
    /// [`crate::leniency::DrawingDefect`] for it.
    #[inline]
    #[must_use]
    pub fn unknown_preset(&self) -> Option<&str> {
        self.unknown_preset.as_deref()
    }

    /// Return the discovered semantic family.
    #[inline]
    #[must_use]
    pub fn kind(&self) -> Kind {
        self.kind
    }

    /// Return the discovered `WordprocessingML` placement.
    #[inline]
    #[must_use]
    pub fn anchor(&self) -> Anchor {
        self.anchor
    }

    /// Return the checked Word 2010 anchor identifier.
    #[inline]
    #[must_use]
    pub fn anchor_id(&self) -> Option<AnchorId> {
        self.anchor_id
    }

    /// Return whether the object contains a text-box story.
    #[inline]
    #[must_use]
    pub fn is_text_box(&self) -> bool {
        self.kind == Kind::TextBox
    }

    /// Set whether the object contains a text-box story.
    #[inline]
    pub fn set_text_box(&mut self, is_text_box: bool) {
        if is_text_box {
            self.kind = Kind::TextBox;
        } else if self.kind == Kind::TextBox {
            self.kind = Kind::Shape;
        }
    }

    /// Return whether the object is inline rather than floating.
    #[inline]
    #[must_use]
    pub fn is_inline(&self) -> bool {
        self.anchor == Anchor::Inline
    }

    /// Set whether the object is inline rather than floating.
    #[inline]
    pub fn set_inline(&mut self, is_inline: bool) {
        self.anchor = if is_inline {
            Anchor::Inline
        } else {
            Anchor::Floating
        };
    }
}

/// Local edits to a Word drawing. Omitted fields retain their current values.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ShapeChange {
    /// Replacement text of an existing text box, with paragraphs separated by LF.
    pub text: Option<String>,
    /// Frame and transform extents in EMUs, width then height.
    pub extent: [Option<i64>; 2],
    /// Alternative text.
    pub alt: Option<String>,
    /// Preset geometry.
    pub geometry: Option<Preset>,
    /// Clockwise rotation in 60,000ths of a degree.
    pub rotation: Option<i32>,
    /// Shape interior.
    pub fill: Option<litchi_drawingml::chart::edit::formatting::Fill>,
    /// Fill opacity in thousandths of one percent.
    pub opacity: Option<u32>,
    /// Outline paint.
    pub line: Option<litchi_drawingml::chart::edit::formatting::Fill>,
    /// Outline width in EMUs.
    pub line_width: Option<u32>,
    /// Outline dash preset.
    pub dash: Option<litchi_drawingml::line::PresetDash>,
    /// Left, top, right and bottom text insets in EMUs.
    pub insets: [Option<i32>; 4],
    /// Vertical text alignment.
    pub anchor: Option<crate::textbox::TextVerticalAnchor>,
    /// Text flow direction.
    pub direction: Option<crate::textbox::TextDirection>,
    /// Grow the shape to fit its text.
    pub auto_fit: Option<bool>,
    /// Add a lower-right drop shadow on insertion only.
    pub shadow: bool,
    /// Placement on a floating frame.
    pub placement: Option<super::FloatingPosition>,
}
