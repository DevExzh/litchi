//! Frame checks and preparation of embedded raster pictures.

mod jpeg;

fn gif(data: &[u8]) -> bool {
    data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a")
}

/// Read PNG, GIF or JPEG pixel dimensions from a prefix of the image.
#[must_use]
pub fn dimensions(data: &[u8]) -> Option<[u32; 2]> {
    let pixels = if data.starts_with(b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR") {
        let size = data.get(16..24)?;
        [
            u32::from_be_bytes(size[..4].try_into().ok()?),
            u32::from_be_bytes(size[4..].try_into().ok()?),
        ]
    } else if gif(data) {
        let size = data.get(6..10)?;
        [
            u32::from(u16::from_le_bytes([size[0], size[1]])),
            u32::from(u16::from_le_bytes([size[2], size[3]])),
        ]
    } else {
        jpeg::dimensions(data)?
    };
    (!pixels.contains(&0)).then_some(pixels)
}

/// Check the framing of one PNG, GIF or JPEG through its first end marker.
/// Trailing data is permitted. This does not decompress the image into pixels.
#[must_use]
pub fn complete(data: &[u8]) -> bool {
    if gif(data) {
        gif_end(data).is_some()
    } else if data.starts_with(&[0xff, 0xd8]) {
        jpeg::check(data).is_some()
    } else {
        litchi_odraw::image::png_frame_len(data).is_some()
    }
}

fn gif_end(data: &[u8]) -> Option<()> {
    let palette = |packed: u8| {
        if packed & 128 != 0 {
            6 << (packed & 7)
        } else {
            0
        }
    };
    let mut rest = data.get(13 + palette(*data.get(10)?)..)?;
    let mut image = false;
    loop {
        match rest.first()? {
            0x3b => return image.then_some(()),
            0x21 => rest = rest.get(2..)?,
            0x2c => {
                if rest.get(5..7)? == [0, 0] || rest.get(7..9)? == [0, 0] {
                    return None;
                }
                rest = rest.get(10 + palette(*rest.get(9)?)..)?;
                if !(2..=8).contains(rest.first()?) || *rest.get(1)? == 0 {
                    return None;
                }
                rest = &rest[1..];
                image = true;
            },
            _ => return None,
        }
        // Extension and image data consist of length-prefixed sub-blocks.
        loop {
            let (&len, tail) = rest.split_first()?;
            rest = tail.get(usize::from(len)..)?;
            if len == 0 {
                break;
            }
        }
    }
}

/// Prepare a bitmap for an OfficeArt host. PNG and JPEG retain their
/// encoding. A 32-bit or top-down DIB and the first frame of a GIF become
/// PNG. Other BMP files lose their file header. PNG rows and TIFF strips
/// must decode under the image limits.
/// Returns `None` for an unreadable image or a limit violation.
#[must_use]
pub fn office_bitmap(data: &[u8], maximum: usize) -> Option<std::borrow::Cow<'_, [u8]>> {
    use std::borrow::Cow;
    let limits = crate::Limits::default();
    if data.len() > maximum.min(limits.max_encoded_bytes) {
        return None;
    }
    let format = if gif(data) {
        complete(data).then_some(image::ImageFormat::Gif)?
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        image::ImageFormat::Tiff
    } else if data.starts_with(b"\x89PNG") {
        complete(data).then_some(image::ImageFormat::Png)?
    } else if data.starts_with(b"\xff\xd8") {
        return (dimensions(data).is_some() && complete(data)).then_some(Cow::Borrowed(data));
    } else {
        let bare = if data.starts_with(b"BM") {
            data.get(14..)?
        } else {
            data
        };
        let dib = crate::dib::Dib::parse(bare, Default::default()).ok()?;
        if bare.len() != data.len() {
            let offset = u32::from_le_bytes(data.get(10..14)?.try_into().ok()?) as usize;
            if offset != 14 + dib.bitmap_info().len() {
                return None;
            }
        }
        // Word loads these DIBs but draws an empty inline frame. The DIB
        // decoder honours explicit alpha masks and ignores BI_RGB padding.
        if dib.info().bit_count == 32 || dib.info().top_down {
            let image = dib.to_dynamic_image().ok()?;
            return as_png(&image, maximum);
        }
        return Some(Cow::Borrowed(bare));
    };
    let mut reader = image::ImageReader::with_format(std::io::Cursor::new(data), format);
    let mut bound = image::Limits::default();
    bound.max_alloc = Some(limits.max_pixels * 4);
    bound.max_image_width = Some(limits.max_width);
    bound.max_image_height = Some(limits.max_height);
    reader.limits(bound);
    let bitmap = reader.decode().ok()?;
    if format != image::ImageFormat::Gif {
        return Some(Cow::Borrowed(data));
    }
    as_png(&bitmap, maximum)
}

fn as_png(image: &image::DynamicImage, maximum: usize) -> Option<std::borrow::Cow<'static, [u8]>> {
    crate::codec::encode(
        image,
        image::ImageFormat::Png,
        maximum.min(crate::Limits::default().max_output_bytes),
    )
    .ok()
    .map(std::borrow::Cow::Owned)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn jpeg_requires_the_last_coded_row() {
        let jpeg = include_bytes!("../../../test-data/images/jpg/abstract1.jpg");
        let mut picture = jpeg.to_vec();
        picture.extend_from_slice(b"trailer");
        assert!(complete(&picture));
        picture.truncate(jpeg.len() / 2);
        picture.extend_from_slice(&[0xff, 0xd9]);
        assert!(!complete(&picture));
    }
}
