//! Shared OpenDocument raster validation and physical frame size.
use crate::{Code, Error, Result};
use crate::{format::odf_units::odf_length, value::Length};
use litchi_imgconv::density::{jpeg_dpi, png_dpi};
use litchi_odf_common::media::authoring::{Format, validate_payload};

#[cfg(any(feature = "ods", feature = "odp"))]
pub(super) fn decode_inline(raw: &[u8]) -> Result<Vec<u8>> {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let encoded: Vec<_> = raw
        .iter()
        .copied()
        .filter(|b| !b.is_ascii_whitespace())
        .collect();
    STANDARD
        .decode(encoded)
        .map_err(|_| Error::new(Code::CorruptFile, "invalid inline picture encoding"))
}

fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
}

pub(super) fn payload(
    src: &str,
    maximum: usize,
    format: litchi_core::FileFormat,
) -> Result<(Vec<u8>, Format, [u32; 2])> {
    let (bytes, media) =
        crate::format::picture_source::read(src, maximum.min(64 * 1024 * 1024), format)?;
    let format = validate_payload(&bytes).map_err(|_| {
        if format == litchi_core::FileFormat::Ods {
            Error::new(
                Code::UnsupportedProperty,
                "the ODS picture editor embeds PNG, JPEG and GIF images",
            )
        } else {
            invalid("expected a PNG, JPEG or GIF picture")
        }
    })?;
    if let Some(media) = media
        && !format.media_type().eq_ignore_ascii_case(media)
        && !(format == Format::Jpeg && media.eq_ignore_ascii_case("image/jpg"))
    {
        return Err(invalid(
            "the data URI media type does not match the picture",
        ));
    }
    let size = dimensions(&bytes)?;
    Ok((bytes, format, size))
}

pub(crate) fn dimensions(bytes: &[u8]) -> Result<[u32; 2]> {
    let size = litchi_imgconv::frame::dimensions(bytes)
        .ok_or_else(|| invalid("invalid or incomplete picture header"))?;
    // This path retains compressed images, including large cameras and
    // panoramas. Rendering limits belong to the bitmap decoder.
    if u64::from(size[0]) * u64::from(size[1]) > 256 * 1024 * 1024 {
        return Err(Error::new(
            Code::LimitExceeded,
            "the picture exceeds the ODF limit of 268435456 pixels",
        ));
    }
    if !litchi_imgconv::frame::complete(bytes) {
        return Err(invalid("invalid or incomplete picture"));
    }
    Ok(size)
}

#[inline(never)]
pub(super) fn natural(bytes: &[u8], [w, h]: [u32; 2]) -> [i64; 2] {
    let (x, y) = png_dpi(bytes)
        .or_else(|| jpeg_dpi(bytes))
        .filter(|&(x, y)| x > 0. && y > 0.)
        .unwrap_or((96., 96.));
    let emu = |pixels: u32, dpi: f64| ((f64::from(pixels) * 914_400. / dpi).round() as i64).max(1);
    [emu(w, x), emu(h, y)]
}

#[cfg(any(feature = "odt", feature = "odp"))]
pub(super) fn geometry(
    [x, y, w, h]: [Option<String>; 4],
    [width, height]: [i64; 2],
) -> [String; 4] {
    let scale = |other: Option<&str>, a: i64, b: i64| {
        let n = other.and_then(|s| Length::parse(s).ok()).map_or(a, |len| {
            (len.emu() as f64 * a as f64 / b as f64).round() as i64
        });
        odf_length(Length::from_emu(n.max(1)))
    };
    let h = h.unwrap_or_else(|| scale(w.as_deref(), height, width));
    let w = w.unwrap_or_else(|| scale(Some(&h), width, height));
    [
        x.unwrap_or_else(|| "0cm".into()),
        y.unwrap_or_else(|| "0cm".into()),
        w,
        h,
    ]
}

#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) use placement::*;
#[cfg(any(feature = "ods", feature = "odp"))]
mod placement {
    use super::{Length, odf_length};
    use litchi_odf_common::drawing::transform::{Motion, turn};
    use std::f64::consts::TAU;

    /// The unturned box in EMU and its clockwise turn in degrees, as stored.
    pub(crate) struct Stored {
        pub(crate) bounds: [f64; 4],
        pub(crate) angle: f64,
        /// Whether the other reading of a mirrored picture is meant.
        #[cfg(feature = "odp")]
        pub(crate) other: bool,
    }

    pub(crate) fn emu(raw: &str) -> Option<f64> {
        Length::parse(raw.trim()).ok().map(|l| l.emu() as f64)
    }

    /// Degrees from zero up to a full turn, at the precision PPTX has.
    pub(crate) fn normalize(degrees: f64) -> f64 {
        ((degrees.rem_euclid(360.) * 60_000.0).round() / 60_000.0).rem_euclid(360.0)
    }

    #[inline(never)]
    pub(crate) fn read_transform(
        [x, y, w, h]: [f64; 4],
        transform: Option<&str>,
    ) -> Option<Stored> {
        let Some(transform) = transform else {
            return Some(Stored {
                bounds: [x, y, w, h],
                angle: 0.0,
                #[cfg(feature = "odp")]
                other: false,
            });
        };
        let motion = Motion::parse(transform, emu)?;
        let centre = turn([x + w / 2.0, y + h / 2.0], motion.clockwise);
        Some(Stored {
            bounds: [
                centre[0] + motion.offset[0] - w / 2.0,
                centre[1] + motion.offset[1] - h / 2.0,
                w,
                h,
            ],
            angle: normalize(motion.clockwise.to_degrees()),
            #[cfg(feature = "odp")]
            other: motion.clockwise.abs() > std::f64::consts::PI + 1e-9,
        })
    }

    /// Undo the rounding of a position that went through the turn: hundredths of
    /// a point and of a millimetre stay what they were, and files of Impress hold
    /// thousandths of a centimetre.
    pub(crate) fn settle(value: f64) -> i64 {
        let nearest = |step: f64| (value / step).round() * step;
        [360.0, 127.0]
            .map(nearest)
            .into_iter()
            .find(|n| (n - value).abs() <= 2.0)
            .unwrap_or_else(|| nearest(360.0)) as i64
    }

    #[inline(never)]
    pub(crate) fn transform([x, y, w, h]: [f64; 4], degrees: f64, other: bool) -> String {
        let clockwise = degrees.to_radians();
        let corner = turn([w / 2.0, h / 2.0], clockwise);
        let [x, y] = [x + w / 2.0 - corner[0], y + h / 2.0 - corner[1]]
            .map(|v| odf_length(Length::from_emu(v.round() as i64)));
        // Impress reads the angle counterclockwise and in radians.
        let mut radians = -clockwise;
        if degrees > 180.0 {
            radians += TAU;
        }
        if other {
            radians += TAU.copysign(radians);
        }
        format!("rotate ({radians}) translate ({x} {y})")
    }

    // Read a producer rectangle once for all five properties. ODF 1.2 and
    // later use commas. Older producers also wrote space-separated lengths.
    #[inline(never)]
    pub(crate) fn rectangle(raw: &str) -> Option<[&str; 4]> {
        if raw == "auto" {
            return Some(["auto"; 4]);
        }
        let raw = raw.trim().strip_prefix("rect(")?.strip_suffix(')')?;
        let mut parts = [""; 4];
        let mut count = 0;
        for edge in raw.split(|c: char| c == ',' || c.is_ascii_whitespace()) {
            if edge.is_empty() {
                continue;
            }
            if edge != "auto" && litchi_odf_common::value::length_or_none(edge).is_none() {
                return None;
            }
            *parts.get_mut(count)? = edge;
            count += 1;
        }
        let [t, r, b, l] = parts;
        (count == 4).then_some([l, t, r, b])
    }
}
