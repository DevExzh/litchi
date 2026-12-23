//! OfficeArt fillBlip can be a local BLIP or a one-based store reference.
use super::{DrawingChange, DrawingDefaults, Field, Fields, Id, Props, Result, Value, invalid};
use crate::writer::blip::{bitmap_payload, replacement_kind};
use litchi_odraw::image::{self, Blip, Kind, builder::BlipBuilder};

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
        if kind != Kind::Dib || data.get(..16)? != &PATTERN_HEADER[..16] {
            return None;
        }
        let rows = data.get(48..80)?;
        let mask = std::array::from_fn(|i| rows[4 * (7 - i)]);
        let colors = [
            defaults.rgb(scalar(Id::FillColor).unwrap_or(0xffffff))?,
            defaults.rgb(scalar(Id::FillBackColor).unwrap_or(0xffffff))?,
        ];
        Some(Self::Pattern(mask, colors))
    }
}

// BITMAPINFOHEADER, black and white RGBQUAD palette.
static PATTERN_HEADER: [u8; 48] = [
    40, 0, 0, 0, 8, 0, 0, 0, 8, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 32, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
    0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 0,
];

impl Fields<'_> {
    pub(super) fn bitmap(&mut self, change: &DrawingChange) -> Result<()> {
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
        let mut dib = [0u8; 80];
        let (mode, kind, data) = match change {
            DrawingChange::Pattern(mask, colors) => {
                dib[..48].copy_from_slice(&PATTERN_HEADER);
                for (i, row) in mask.iter().rev().enumerate() {
                    dib[48 + 4 * i] = *row;
                }
                for (id, [r, g, b]) in [Id::FillColor, Id::FillBackColor].into_iter().zip(*colors) {
                    self.set(id, i32::from_le_bytes([r, g, b, 0]))?;
                }
                (1, Kind::Dib, dib.as_slice())
            },
            DrawingChange::Image { kind, tiled, data } => {
                (if *tiled { 2 } else { 3 }, *kind, data.as_ref())
            },
            _ => return Err(invalid("expected a bitmap fill")),
        };
        let mut bytes = Vec::new();
        let bad = || invalid("expected a valid PPT bitmap");
        BlipBuilder::bitmap(kind, data)
            .map_err(|_| bad())?
            .write(&mut bytes, image::Limits::default())
            .map_err(|_| bad())?;
        self.set(Id::FillType, mode)?;
        self.0.insert(
            Id::FillBlip.raw(),
            Field {
                flags: 0x8000,
                value: i32::try_from(bytes.len()).map_err(|_| bad())?,
                data: bytes.into(),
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
