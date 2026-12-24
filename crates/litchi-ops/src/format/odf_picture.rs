//! Shared OpenDocument raster validation and physical frame size.
use crate::{Code, Error, Result, format::odf_units::odf_length, value::Length};
use litchi_imgconv::density::{jpeg_dpi, png_dpi};
use litchi_odf_common::media::authoring::{Format, validate_payload};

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
    let format =
        validate_payload(&bytes).map_err(|_| invalid("expected a PNG, JPEG or GIF picture"))?;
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

pub(super) fn natural(bytes: &[u8], [w, h]: [u32; 2]) -> [i64; 2] {
    let (x, y) = png_dpi(bytes)
        .or_else(|| jpeg_dpi(bytes))
        .filter(|&(x, y)| x > 0. && y > 0.)
        .unwrap_or((96., 96.));
    let emu = |pixels: u32, dpi: f64| ((f64::from(pixels) * 914_400. / dpi).round() as i64).max(1);
    [emu(w, x), emu(h, y)]
}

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
