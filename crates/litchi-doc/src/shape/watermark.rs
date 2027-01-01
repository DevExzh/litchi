//! Named floating header shapes in binary Word documents.
use crate::parts::spa::ShapeAnchor;
use litchi_odraw::prop::{Id, Props};

/// One copy of a WordArt or picture watermark in a header.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Watermark {
    pub(crate) anchor: ShapeAnchor,
    /// WordArt text, absent for a picture.
    pub text: Option<String>,
    /// WordArt font family.
    pub font: Option<String>,
    /// Direct RGB fill colour.
    pub color: Option<(u8, u8, u8)>,
    /// Clockwise rotation in 16.16 degrees.
    pub rotation: i32,
    /// Opacity in 16.16 units.
    pub opacity: Option<i32>,
    /// WordArt font size in 16.16 points.
    pub size: Option<i32>,
    /// Whether the picture is drawn with changed brightness or contrast.
    pub washout: bool,
}

impl Watermark {
    /// The shape and its header-story-relative character position.
    #[must_use]
    pub const fn anchor(&self) -> &ShapeAnchor {
        &self.anchor
    }

    /// Width and height of the anchor rectangle in twips.
    #[must_use]
    pub fn extent(&self) -> Option<(i32, i32)> {
        let s = self.anchor.spa;
        let (w, h) = (s.right.checked_sub(s.left)?, s.bottom.checked_sub(s.top)?);
        Some(if turned(self.rotation) {
            (h, w)
        } else {
            (w, h)
        })
    }

    pub(crate) fn read(props: &Props<'_>, native: u16, anchor: ShapeAnchor) -> Option<Self> {
        let string = |id| {
            let (bytes, rest) = props.get_binary(id)?.as_chunks::<2>();
            if !rest.is_empty() {
                return None;
            }
            char::decode_utf16(
                bytes
                    .iter()
                    .copied()
                    .map(u16::from_le_bytes)
                    .take_while(|u| *u != 0),
            )
            .collect::<Result<String, _>>()
            .ok()
        };
        let name = string(Id::GroupName)?;
        let picture = native == litchi_odraw::shape::Native::PICTURE.raw();
        let named = |prefix: &str| {
            name.get(..prefix.len())
                .is_some_and(|n| n.eq_ignore_ascii_case(prefix))
        };
        if !(named("PowerPlusWaterMarkObject") || picture && named("WordPictureWatermark")) {
            return None;
        }
        let text = if picture {
            None
        } else {
            Some(string(Id::GeoTextUnicode)?)
        };
        Some(Self {
            anchor,
            text,
            font: string(Id::GeoTextFontFamilyName),
            color: (!picture).then(|| props.get_fill_color()).flatten(),
            rotation: props
                .get_int(Id::Rotation)
                .unwrap_or(0)
                .rem_euclid(360 << 16),
            opacity: props.get_int(Id::FillOpacity),
            size: props.get_int(Id::GeoTextDefaultPointSize),
            washout: picture
                && (props.has(Id::PictureBrightness) || props.has(Id::PictureContrast)),
        })
    }
}

/// Properties to update on all copies of the header watermark.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct WatermarkUpdate {
    /// WordArt text.
    pub text: Option<String>,
    /// WordArt font family.
    pub font: Option<String>,
    /// Direct RGB fill colour.
    pub color: Option<(u8, u8, u8)>,
    /// Clockwise rotation in 16.16 degrees.
    pub rotation: Option<i32>,
    /// WordArt opacity in 16.16 units, from zero through one.
    pub opacity: Option<i32>,
    /// WordArt font size in 16.16 points.
    pub size: Option<i32>,
    /// Unrotated frame width in twips.
    pub width: Option<i32>,
    /// Unrotated frame height in twips.
    pub height: Option<i32>,
}

/// Word stores the frame around the same centre, with its axes exchanged
/// between 45 and 135 degrees and between 225 and 315 degrees.
pub(crate) fn turned(rotation: i32) -> bool {
    (45 << 16..135 << 16).contains(&rotation.rem_euclid(180 << 16))
}

impl WatermarkUpdate {
    /// Longest font family name Word keeps, in UTF-16 code units.
    pub const MAX_FONT_UNITS: usize = 31;
    /// Maximum length of one WordArt string in UTF-16 code units.
    pub const MAX_TEXT_UNITS: usize = 32767;
}
