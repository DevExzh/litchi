//! Header and frame checks for embedded raster pictures without pixel buffers.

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
