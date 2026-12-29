//! Shape settings beyond [`ShapeProperties`](super::ShapeProperties):
//! any `OfficeArt` shape type, a placeholder role, and the text-body layout.
//!
//! Pass them to [`Builder::add_shape_with`](super::Builder::add_shape_with).

use crate::PlaceholderKind;
use crate::odraw::Native;

/// Vertical anchoring of a shape's text (`anchorText`, [MS-ODRAW] 2.3.21.4).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextAnchor {
    /// Text starts at the top.
    Top,
    /// Text is centered vertically.
    Middle,
    /// Text ends at the bottom.
    Bottom,
}

impl TextAnchor {
    const fn raw(self) -> u32 {
        match self {
            Self::Top => 0,
            Self::Middle => 1,
            Self::Bottom => 2,
        }
    }
}

/// Inner margins of a shape's text, in EMUs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TextInsets {
    /// Left margin.
    pub left: u32,
    /// Top margin.
    pub top: u32,
    /// Right margin.
    pub right: u32,
    /// Bottom margin.
    pub bottom: u32,
}

/// Layout of a shape's text body.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct TextLayout {
    /// Vertical anchoring; `None` keeps the default (top).
    pub anchor: Option<TextAnchor>,
    /// Inner margins; `None` keeps the defaults.
    pub insets: Option<TextInsets>,
    /// Whether text wraps at the shape's width; `None` keeps the default.
    pub wrap: Option<bool>,
    /// Whether the shape grows to fit its text.
    pub fit_shape_to_text: Option<bool>,
    /// Text runs top to bottom (rotated a quarter turn clockwise).
    pub vertical: bool,
}

/// The parts of a picture cut away from each edge, as fractions of the
/// picture in 100000ths (`cropFrom*`, [MS-ODRAW] 2.3.23.1).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct PictureCrop {
    /// Cut from the left edge.
    pub left: i32,
    /// Cut from the top edge.
    pub top: i32,
    /// Cut from the right edge.
    pub right: i32,
    /// Cut from the bottom edge.
    pub bottom: i32,
}

/// The role of a placeholder shape: its kind and, for text, the
/// `TextTypeEnum` its text box carries.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PlaceholderRole {
    /// The placeholder kind written in the shape's `PlaceholderAtom`.
    pub kind: PlaceholderKind,
}

impl PlaceholderRole {
    /// The `TextHeaderAtom` text type of text in this placeholder.
    pub(crate) const fn text_type(self) -> u32 {
        match self.kind {
            PlaceholderKind::MasterTitle
            | PlaceholderKind::Title
            | PlaceholderKind::VerticalTitle => 0,
            PlaceholderKind::MasterCenterTitle | PlaceholderKind::CenterTitle => 6,
            PlaceholderKind::MasterBody | PlaceholderKind::Body | PlaceholderKind::VerticalBody => {
                1
            },
            PlaceholderKind::MasterSubTitle | PlaceholderKind::SubTitle => 5,
            PlaceholderKind::MasterNotesBody | PlaceholderKind::NotesBody => 2,
            PlaceholderKind::Object | PlaceholderKind::VerticalObject => 1,
            _ => 4,
        }
    }
}

/// Nonvisual properties of a group or table, independent of its children.
#[derive(Debug, Clone, Default)]
#[non_exhaustive]
pub struct GroupFrame {
    /// Name in the selection pane.
    pub name: Option<String>,
    /// Alternative text.
    pub description: Option<String>,
    /// Hide the group on the slide.
    pub hidden: bool,
    /// Action attached to the whole group.
    pub click: Option<crate::Interaction>,
}

/// Settings of one shape beyond its [`ShapeProperties`](super::ShapeProperties).
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ShapeOptions {
    /// The exact `OfficeArt` shape type, overriding the one
    /// [`ShapeProperties::shape_type`](super::ShapeProperties::shape_type)
    /// implies.
    pub officeart_type: Option<Native>,
    /// The placeholder this shape fills.
    pub placeholder: Option<PlaceholderRole>,
    /// The layout of the shape's text body.
    pub text_layout: Option<TextLayout>,
    /// The cropping of a picture shape.
    pub crop: Option<PictureCrop>,
    /// Name shown in the selection pane.
    pub name: Option<String>,
    /// Alternative text of the drawing.
    pub description: Option<String>,
    /// Hide the drawing in the slide show.
    pub hidden: bool,
}

impl ShapeOptions {
    /// No settings: the shape type implied by its properties, no placeholder,
    /// default text layout.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Sets [`Self::officeart_type`].
    #[must_use]
    pub const fn officeart_type(mut self, shape_type: Native) -> Self {
        self.officeart_type = Some(shape_type);
        self
    }

    /// Sets [`Self::placeholder`].
    #[must_use]
    pub const fn placeholder(mut self, kind: PlaceholderKind) -> Self {
        self.placeholder = Some(PlaceholderRole { kind });
        self
    }

    /// Sets [`Self::text_layout`].
    #[must_use]
    pub const fn text_layout(mut self, layout: TextLayout) -> Self {
        self.text_layout = Some(layout);
        self
    }

    /// Sets [`Self::crop`].
    #[must_use]
    pub const fn crop(mut self, crop: PictureCrop) -> Self {
        self.crop = Some(crop);
        self
    }

    /// The cropping and text-layout properties as `(property id, value)`
    /// pairs.
    pub(crate) fn text_properties(&self) -> Vec<(u16, u32)> {
        let mut properties = Vec::new();
        if self.hidden {
            properties.push((0x03bf, 0x0002_0002));
        }
        if let Some(crop) = self.crop {
            // 16.16 fixed-point fractions.
            let fixed =
                |value: i32| (i64::from(value.clamp(-100_000, 100_000)) * 65_536 / 100_000) as i32;
            properties.push((0x0100, fixed(crop.top).cast_unsigned()));
            properties.push((0x0101, fixed(crop.bottom).cast_unsigned()));
            properties.push((0x0102, fixed(crop.left).cast_unsigned()));
            properties.push((0x0103, fixed(crop.right).cast_unsigned()));
        }
        let Some(layout) = self.text_layout else {
            return properties;
        };
        if let Some(insets) = layout.insets {
            properties.push((0x0081, insets.left));
            properties.push((0x0082, insets.top));
            properties.push((0x0083, insets.right));
            properties.push((0x0084, insets.bottom));
        }
        if let Some(wrap) = layout.wrap {
            properties.push((0x0085, if wrap { 0 } else { 2 }));
        }
        if let Some(anchor) = layout.anchor {
            properties.push((0x0087, anchor.raw()));
        }
        if layout.vertical {
            properties.push((0x0088, 1));
        }
        if let Some(fit) = layout.fit_shape_to_text {
            // fFitShapeToText is bit 1 of the text boolean group, its use
            // flag bit 17.
            properties.push((0x00BF, (1 << 17) | (u32::from(fit) << 1)));
        }
        properties
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::odraw::ShapeExt as _;
    use crate::odraw::prop::Id;
    use crate::writer::{Builder, ShapeProperties, ShapeType};

    #[test]
    fn shape_options_survive_a_round_trip() {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        let properties = ShapeProperties {
            shape_type: ShapeType::Rectangle,
            x: 914_400,
            y: 457_200,
            width: 1_828_800,
            height: 914_400,
            text: Some("Title text".to_owned()),
            ..ShapeProperties::default()
        };
        let options = ShapeOptions::new()
            .officeart_type(Native::from_raw(5))
            .placeholder(PlaceholderKind::Title)
            .text_layout(TextLayout {
                anchor: Some(TextAnchor::Middle),
                insets: Some(TextInsets {
                    left: 1000,
                    top: 2000,
                    right: 3000,
                    bottom: 4000,
                }),
                wrap: Some(false),
                fit_shape_to_text: Some(true),
                vertical: false,
            });
        builder.add_shape_with(slide, properties, options).unwrap();
        assert!(
            builder
                .add_shape_with(
                    slide,
                    ShapeProperties {
                        width: -1,
                        ..ShapeProperties::default()
                    },
                    ShapeOptions::new()
                )
                .is_err()
        );
        let package = builder.build().unwrap();
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide_at(0).unwrap().unwrap();
        let drawing = slide
            .record()
            .find_child(crate::RecordType::PPDrawing)
            .unwrap();
        let shapes = crate::odraw::parse(drawing.data.as_slice(), &Default::default()).unwrap();
        let shape = shapes
            .iter()
            .find(|shape| shape.native_kind().raw() == 5)
            .unwrap();
        assert_eq!(
            shape
                .placeholder()
                .unwrap()
                .map(|placeholder| placeholder.kind),
            Some(PlaceholderKind::Title)
        );
        assert_eq!(shape.text().unwrap().as_deref(), Some("Title text"));
        let props = shape.props();
        assert_eq!(props.get_int(Id::AnchorText), Some(1));
        assert_eq!(props.get_int(Id::TextTop), Some(2000));
        assert_eq!(props.get_int(Id::WrapText), Some(2));
        assert_eq!(props.get_bool(Id::FitShapeToText), Some(true));
        let anchor = crate::odraw::anchor(shape).unwrap().unwrap();
        assert_eq!((anchor.left(), anchor.top()), (576, 288));
    }

    #[test]
    fn crop_and_text_hyperlinks_are_written() {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        let link = builder.add_hyperlink(crate::writer::Hyperlink::url("https://example.com/"));
        let interaction = builder.hyperlink_interaction(link).unwrap();
        assert!(builder.hyperlink_interaction(99).is_none());
        let properties = ShapeProperties {
            shape_type: ShapeType::TextBox,
            width: 914_400,
            height: 457_200,
            text: Some("see link".to_owned()),
            text_interactions: vec![
                crate::TextInteraction::new(crate::TextRange::new(4, 8).unwrap(), interaction)
                    .unwrap(),
            ],
            ..ShapeProperties::default()
        };
        builder
            .add_shape_with(
                slide,
                properties,
                ShapeOptions::new().crop(PictureCrop {
                    left: 50_000,
                    ..PictureCrop::default()
                }),
            )
            .unwrap();
        let package = builder.build().unwrap();
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide_at(0).unwrap().unwrap();
        let drawing = slide
            .record()
            .find_child(crate::RecordType::PPDrawing)
            .unwrap();
        let shapes = crate::odraw::parse(drawing.data.as_slice(), &Default::default()).unwrap();
        let shape = shapes
            .iter()
            .find(|shape| shape.textbox().is_some())
            .unwrap();
        assert_eq!(shape.props().get_int(Id::BlipCropFromLeft), Some(32_768));
        let ranges = shape.text_interactions().unwrap();
        assert_eq!((ranges[0].range.begin(), ranges[0].range.end()), (4, 8));
    }
}
