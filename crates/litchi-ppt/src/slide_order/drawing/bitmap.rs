//! OfficeArt fillBlip can be a local BLIP or a one-based store reference.
use super::{DrawingChange, DrawingDefaults, Field, Fields, Id, Props, Result, Value, invalid};
use crate::writer::blip::{bitmap_payload, replacement_kind};
use litchi_odraw::image::{Blip, Kind};
use std::borrow::Cow;

impl DrawingChange {
    /// A stretched picture or tiled texture from a PNG, JPEG, BMP or TIFF file.
    ///
    /// # Errors
    ///
    /// Refuses a malformed or unsupported image.
    pub fn image_fill(data: &[u8], tiled: bool) -> std::result::Result<Self, super::Refusal> {
        let kind = replacement_kind(data)?;
        let data = bitmap_payload(data);
        Ok(Self::Image {
            kind,
            tiled,
            data: data.into(),
        })
    }

    /// Read a pattern, picture or texture. A stored picture is resolved
    /// only when the shape actually uses a bitmap fill.
    pub fn read_bitmap(
        props: &Props<'_>,
        defaults: &DrawingDefaults,
        pictures: &mut crate::presentation::FillPictures<'_>,
    ) -> Option<Self> {
        let scalar = |id| props.get_int(id).or_else(|| defaults.scalar(id));
        let mode @ 1..=3 = scalar(Id::FillType)? else {
            return None;
        };
        if !defaults.filled(props) {
            return None;
        }
        let (kind, data): (Kind, std::sync::Arc<[u8]>) = match props.get(Id::FillBlip) {
            Some(Value::Complex(bytes)) => {
                let blip = Blip::parse(bytes, Default::default()).ok()?;
                (blip.kind(), blip.data().into())
            },
            _ => pictures.get(scalar(Id::FillBlip)? as u32)?,
        };
        if mode != 1 {
            return Some(Self::Image {
                kind,
                tiled: mode == 2,
                data,
            });
        }
        // Monochrome pattern DIBs have two palette entries and DWORD-aligned
        // rows, stored bottom up for positive heights.
        if kind != Kind::Dib || data.get(..20)? != &PATTERN_HEADER[..20] {
            return None;
        }
        let rows = data.get(48..80)?;
        // The black palette entry paints the background. PowerPoint
        // writes white first, but other producers reverse the palette.
        let invert = match data.get(40..48)? {
            [255, 255, 255, _, 0, 0, 0, _] => 255,
            [0, 0, 0, _, 255, 255, 255, _] => 0,
            _ => return None,
        };
        let mask = std::array::from_fn(|i| rows[4 * (7 - i)] ^ invert);
        let colors = [
            defaults.rgb(scalar(Id::FillColor).unwrap_or(0xffffff))?,
            defaults.rgb(scalar(Id::FillBackColor).unwrap_or(0xffffff))?,
        ];
        Some(Self::Pattern(mask, colors))
    }
}

// BITMAPINFOHEADER and two RGBQUADs, white first, then black.
static PATTERN_HEADER: [u8; 48] = [
    40, 0, 0, 0, 8, 0, 0, 0, 8, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 32, 0, 0, 0, 137, 11, 0, 0, 137,
    11, 0, 0, 2, 0, 0, 0, 2, 0, 0, 0, 255, 255, 255, 0, 0, 0, 0, 0,
];

impl DrawingChange {
    pub(super) fn bitmap_payload(&self) -> Option<(Kind, Cow<'_, [u8]>)> {
        match self {
            Self::Pattern(mask, _) => {
                let mut dib = vec![0; 80];
                dib[..48].copy_from_slice(&PATTERN_HEADER);
                for (i, row) in mask.iter().rev().enumerate() {
                    dib[48 + 4 * i] = !row;
                }
                Some((Kind::Dib, Cow::Owned(dib)))
            },
            Self::Image { kind, data, .. } => Some((*kind, Cow::Borrowed(data))),
            _ => None,
        }
    }
}

/// Size and origin of the bitmap in a fill, in the order of [`PLACEMENT`].
/// An absent value uses the default of the property.
pub(super) type Placement = [Option<i32>; 7];

const PLACEMENT: [Id; 7] = [
    Id::FillWidth,
    Id::FillHeight,
    Id::FillDzType,
    Id::FillOriginX,
    Id::FillOriginY,
    Id::FillShapeOriginX,
    Id::FillShapeOriginY,
];

/// [MS-ODRAW] 2.3.7.28 to 2.3.7.31 measure both origins from the center.
/// This aligns the top left of the tile to the top left of the page.
pub(super) const TOP_LEFT: Placement = [
    None,
    None,
    None,
    Some(-32768),
    Some(-32768),
    Some(-32768),
    Some(-32768),
];

pub(super) fn placement(props: &Props<'_>) -> Placement {
    PLACEMENT.map(|id| props.get_int(id))
}

impl Fields<'_> {
    /// Replace the size and origin of the bitmap, including those that
    /// a hidden local fill left behind.
    pub(super) fn place(&mut self, placement: Placement) -> Result<()> {
        for (id, value) in PLACEMENT.into_iter().zip(placement) {
            if let Some(value) = value {
                self.set(id, value)?;
            } else {
                self.0.remove(&id.raw());
            }
        }
        Ok(())
    }

    pub(super) fn drop_bitmap(&mut self) {
        self.drop_fill_fields(|id| matches!(id, 0x186..=0x18a | 0x195 | 0x198..=0x19b));
    }

    pub(super) fn bitmap(&mut self, change: &DrawingChange, slot: u32) -> Result<()> {
        if slot == 0 {
            return Err(invalid("a bitmap fill needs a picture store slot"));
        }
        if self.get(Id::FillBlipFlags)?.unwrap_or(0) & 12 != 0 {
            return Err(super::Error::Refused(super::Refusal::UnsupportedElement {
                element: if matches!(change, DrawingChange::Pattern(..)) {
                    "pattern"
                } else {
                    "image"
                },
                reason: "the shape fill uses a linked picture",
            }));
        }
        self.drop_bitmap();
        let mode = match change {
            DrawingChange::Pattern(mask, colors) => {
                if let Some(preset) = super::pattern::preset(*mask) {
                    self.label(Id::FillBlipName, preset.label())?;
                }
                for (id, [r, g, b]) in [Id::FillColor, Id::FillBackColor].into_iter().zip(*colors) {
                    self.set(id, i32::from_le_bytes([r, g, b, 0]))?;
                }
                1
            },
            DrawingChange::Image { tiled, .. } => {
                if *tiled {
                    2
                } else {
                    3
                }
            },
            _ => return Err(invalid("expected a bitmap fill")),
        };
        self.set(Id::FillType, mode)?;
        self.0.insert(
            Id::FillBlip.raw(),
            Field {
                flags: 0x4000,
                value: slot as i32,
                data: Cow::Borrowed(&[]),
            },
        );
        self.bit(0x1bf, 16, true)
    }
}

impl DrawingChange {
    pub(super) fn replaces_paint(&self) -> bool {
        self.is_shape_fill()
            || matches!(self, Self::Fill(_) | Self::ClearImage | Self::ClearPattern)
    }

    pub(super) fn is_bitmap(&self) -> bool {
        matches!(self, Self::Pattern(..) | Self::Image { .. })
    }

    /// Whether this assignment specifies a complete gradient or bitmap fill.
    #[must_use]
    pub fn is_shape_fill(&self) -> bool {
        self.is_bitmap() || matches!(self, Self::Gradient(_) | Self::GradientStops { .. })
    }
}

impl Fields<'_> {
    pub(super) fn same_image(
        &self,
        change: &DrawingChange,
        defaults: &DrawingDefaults,
        slot: u32,
    ) -> bool {
        let DrawingChange::Image { tiled, kind, data } = change else {
            return false;
        };
        let mode = if *tiled { 2 } else { 3 };
        if self
            .get(Id::FillType)
            .ok()
            .flatten()
            .or_else(|| defaults.scalar(Id::FillType))
            != Some(mode)
            || !matches!(self.flag(defaults, 0x1bf, 16), Ok(None | Some(true)))
        {
            return false;
        }
        let Some(field) = self.0.get(&Id::FillBlip.raw()) else {
            return false;
        };
        if field.flags == 0x4000 {
            return field.value == slot as i32;
        }
        field.flags & 0x8000 != 0
            && Blip::parse(&field.data, Default::default())
                .is_ok_and(|b| b.kind() == *kind && b.data() == data.as_ref())
    }
}
