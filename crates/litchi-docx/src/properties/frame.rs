//! Floating paragraphs and drop caps (ECMA-376 §17.3.1.11).
use super::scan::Context;
use super::value::{Sign, Twips, Unit, integer, measure, vocabulary};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::BytesStart;

vocabulary! {
    /// The reference for a frame's horizontal or vertical position.
    pub enum FrameAnchor {
        /// Relative to the page.
        Page = "page",
        /// Relative to the margins.
        Margin = "margin",
        /// Relative to the surrounding text.
        Text = "text",
    }
}

vocabulary! {
    /// Text flow around a paragraph frame.
    pub enum FrameWrap {
        /// Let Word choose.
        Auto = "auto",
        /// No wrapping.
        None = "none",
        /// Keep text above or below the frame.
        NotBeside = "notBeside",
        /// Wrap on either side.
        Around = "around",
        /// Wrap through the frame contour.
        Through = "through",
        /// Wrap tightly.
        Tight = "tight",
    }
}

vocabulary! {
    /// Placement of a dropped initial.
    pub enum DropCap {
        /// Ordinary frame.
        None = "none",
        /// In the surrounding text.
        Drop = "drop",
        /// In the margin.
        Margin = "margin",
    }
}

/// Direct paragraph frame properties (`w:framePr`).
#[derive(Debug, Default, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct ParagraphFrame {
    /// Frame width.
    pub width: Option<Twips>,
    /// Frame height.
    pub height: Option<Twips>,
    /// Horizontal offset.
    pub x: Option<Twips>,
    /// Vertical offset.
    pub y: Option<Twips>,
    /// Horizontal clearance from text.
    pub horizontal_space: Option<Twips>,
    /// Vertical clearance from text.
    pub vertical_space: Option<Twips>,
    /// Horizontal origin.
    pub horizontal_anchor: Option<FrameAnchor>,
    /// Vertical origin.
    pub vertical_anchor: Option<FrameAnchor>,
    /// Wrapping of other text.
    pub wrap: Option<FrameWrap>,
    /// Placement of the initial.
    pub drop_cap: Option<DropCap>,
    /// Height of the initial in lines.
    pub lines: Option<i64>,
    /// The source repeats `w:framePr`, so a single edit would be ambiguous.
    pub repeated: bool,
    pub(super) partial: bool,
    pub(super) aligned: [bool; 2],
}

impl ParagraphFrame {
    pub(super) fn read(
        context: &Context<'_>,
        element: &BytesStart<'_>,
    ) -> crate::Result<Box<Self>> {
        let mut f = Box::<Self>::default();
        context.attributes(element, |name, raw| {
            let twips = |sign| measure(&raw, Unit::Twips, sign).map(Twips);
            match name {
                b"w" => f.width = twips(Sign::Unsigned),
                b"h" => f.height = twips(Sign::Unsigned),
                b"x" => f.x = twips(Sign::Signed),
                b"y" => f.y = twips(Sign::Signed),
                b"hSpace" => f.horizontal_space = twips(Sign::Unsigned),
                b"vSpace" => f.vertical_space = twips(Sign::Unsigned),
                b"hAnchor" => f.horizontal_anchor = FrameAnchor::from_xml(&raw),
                b"vAnchor" => f.vertical_anchor = FrameAnchor::from_xml(&raw),
                b"wrap" => f.wrap = FrameWrap::from_xml(&raw),
                b"dropCap" => f.drop_cap = DropCap::from_xml(&raw),
                b"lines" => f.lines = integer(&raw),
                b"xAlign" => f.aligned[0] = true,
                b"yAlign" => f.aligned[1] = true,
                _ => {},
            }
        })?;
        // A malformed or unknown attribute must not prevent reading the
        // rest of the paragraph. Keep its bytes when another field changes.
        // Only Word attributes reach the visitor. Count extension attributes
        // too, without decoding them or walking the paragraph a second time.
        let known = f.known() + f.aligned.iter().filter(|v| **v).count();
        let raw = element.attributes_raw();
        f.partial = raw.iter().filter(|&&b| b == b'=').count() > known
            && element
                .unchecked_attributes()
                .flatten()
                .filter(|a| a.key.as_namespace_binding().is_none())
                .count()
                > known;
        Ok(f)
    }

    fn known(&self) -> usize {
        [
            self.width.is_some(),
            self.height.is_some(),
            self.x.is_some(),
            self.y.is_some(),
            self.horizontal_space.is_some(),
            self.vertical_space.is_some(),
            self.horizontal_anchor.is_some(),
            self.vertical_anchor.is_some(),
            self.wrap.is_some(),
            self.drop_cap.is_some(),
            self.lines.is_some(),
        ]
        .into_iter()
        .filter(|v| *v)
        .count()
    }

    /// Whether no supported frame attribute is present.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.known() == 0
    }

    /// Whether some of the frame cannot be reconstructed from the public fields.
    #[must_use]
    pub fn has_unmodeled_attributes(&self) -> bool {
        self.repeated || self.partial || self.aligned.contains(&true)
    }

    /// A numeric horizontal offset replaces horizontal alignment.
    pub fn set_x(&mut self, offset: Option<Twips>) {
        self.x = offset;
        if offset.is_some() {
            self.aligned[0] = false;
        }
    }

    /// A numeric vertical offset replaces vertical alignment.
    pub fn set_y(&mut self, offset: Option<Twips>) {
        self.y = offset;
        if offset.is_some() {
            self.aligned[1] = false;
        }
    }
}
