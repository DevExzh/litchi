//! Render the visible region when the composition carries only a picture and its extent.
use super::{Budget, ImageData, ImageKind, r};
use image::codecs::{jpeg::JpegEncoder, png::PngEncoder};
use image::{ColorType, DynamicImage, ImageDecoder, ImageEncoder, ImageReader, RgbaImage};
use litchi_imgconv::Limits;
use std::io::Cursor;

fn axis(pixels: u32, near: i32, far: i32) -> Option<(u32, i64)> {
    let edge = |fraction: i32| {
        let n = i64::from(fraction) * i64::from(pixels);
        (n + n.signum() * 50_000) / 100_000
    };
    let offset = edge(near);
    let end = i64::from(pixels) - edge(far);
    let size = u32::try_from(end - offset).ok()?;
    (size > 0 && end > 0 && offset < i64::from(pixels)).then_some((size, -offset))
}

pub(super) fn render(
    pic: &r::Picture<'_>,
    image: &mut ImageData,
    lim: &Limits,
    budget: &mut Budget,
) -> Option<(i64, i64)> {
    let [l, t, r, b] = pic.crop_percentages()?;
    let [Some(width), Some(height)] = pic.display_twips() else {
        return None;
    };
    if width <= 0 || height <= 0 || image.bytes.len() > lim.max_encoded_bytes {
        return None;
    }
    let format = super::raster_format(image.kind)?;
    let mut reader = ImageReader::with_format(Cursor::new(&image.bytes), format);
    let mut bounds = image::Limits::default();
    bounds.max_image_width = Some(lim.max_width);
    bounds.max_image_height = Some(lim.max_height);
    bounds.max_alloc = Some(lim.max_uncompressed_bytes as u64);
    reader.limits(bounds);
    let mut decoder = reader.into_decoder().ok()?;
    let (w, h) = decoder.dimensions();
    let (cw, x) = axis(w, l, r)?;
    let (ch, y) = axis(h, t, b)?;
    let fits = |w: u32, h: u32| {
        w <= lim.max_width
            && h <= lim.max_height
            && u64::from(w) * u64::from(h)
                <= lim.max_pixels.min((lim.max_uncompressed_bytes / 4) as u64)
    };
    if !fits(w, h) || !fits(cw, ch) {
        return None;
    }
    let extent = (i64::from(width) * 635, i64::from(height) * 635);
    if (cw, ch, x, y) == (w, h, 0, 0) {
        return Some(extent);
    }
    if !budget.render(u64::from(w) * u64::from(h) + u64::from(cw) * u64::from(ch)) {
        return None;
    }
    let profile = decoder.icc_profile().ok().flatten();
    let raster = DynamicImage::from_decoder(decoder).ok()?;
    let inside =
        x <= 0 && y <= 0 && i64::from(cw) - x <= i64::from(w) && i64::from(ch) - y <= i64::from(h);
    let result = if inside {
        raster.crop_imm(x.unsigned_abs() as u32, y.unsigned_abs() as u32, cw, ch)
    } else {
        // Signed offsets let negative crop distances extend an edge with transparency.
        let mut result = RgbaImage::new(cw, ch);
        image::imageops::replace(&mut result, &raster.into_rgba8(), x, y);
        DynamicImage::ImageRgba8(result)
    };
    let color = result.color();
    // The decoder turns CMYK into RGB, which the old profile does not describe.
    let space: &[u8] = if color.has_color() { b"RGB " } else { b"GRAY" };
    let profile = profile.filter(|p| p.get(16..20) == Some(space));
    let mut bytes = Vec::new();
    // A photograph would grow many times as PNG.
    let jpeg = image.kind == ImageKind::Jpeg && matches!(color, ColorType::L8 | ColorType::Rgb8);
    if jpeg {
        let mut encoder = JpegEncoder::new_with_quality(&mut bytes, 95);
        if let Some(profile) = profile {
            encoder.set_icc_profile(profile).ok()?;
        }
        result.write_with_encoder(encoder).ok()?;
    } else {
        let mut encoder = PngEncoder::new(&mut bytes);
        if let Some(profile) = profile {
            encoder.set_icc_profile(profile).ok()?;
        }
        result.write_with_encoder(encoder).ok()?;
    }
    let growth = bytes.len().saturating_sub(image.bytes.len());
    if bytes.len() > lim.max_output_bytes || !budget.grow(growth) {
        return None;
    }
    // The spare capacity would count against the size limit of the document.
    bytes.shrink_to_fit();
    let kind = if jpeg { image.kind } else { ImageKind::Png };
    *image = ImageData { kind, bytes };
    Some(extent)
}
