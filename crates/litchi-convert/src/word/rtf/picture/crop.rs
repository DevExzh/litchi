//! Render the visible region when the composition carries only a picture and its extent.
use super::{ImageData, ImageKind, r};
use image::{DynamicImage, ImageDecoder, ImageFormat, ImageReader, RgbaImage};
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
) -> Option<(i64, i64)> {
    let [l, t, r, b] = pic.crop_percentages()?;
    let [Some(width), Some(height)] = pic.display_twips() else {
        return None;
    };
    if width <= 0 || height <= 0 || image.bytes.len() > lim.max_encoded_bytes {
        return None;
    }
    let format = match image.kind {
        ImageKind::Png => ImageFormat::Png,
        ImageKind::Jpeg => ImageFormat::Jpeg,
        ImageKind::Bmp => ImageFormat::Bmp,
        _ => return None,
    };
    let mut reader = ImageReader::with_format(Cursor::new(&image.bytes), format);
    let mut bounds = image::Limits::default();
    bounds.max_image_width = Some(lim.max_width);
    bounds.max_image_height = Some(lim.max_height);
    bounds.max_alloc = Some(lim.max_uncompressed_bytes as u64);
    reader.limits(bounds);
    let decoder = reader.into_decoder().ok()?;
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
    let raster = DynamicImage::from_decoder(decoder).ok()?.into_rgba8();
    // Signed offsets let negative crop distances extend an edge with transparency.
    let mut result = RgbaImage::new(cw, ch);
    image::imageops::replace(&mut result, &raster, x, y);
    let mut out = Cursor::new(Vec::new());
    DynamicImage::ImageRgba8(result)
        .write_to(&mut out, ImageFormat::Png)
        .ok()?;
    let bytes = out.into_inner();
    if bytes.len() > lim.max_output_bytes {
        return None;
    }
    *image = ImageData {
        kind: ImageKind::Png,
        bytes,
    };
    Some(extent)
}
