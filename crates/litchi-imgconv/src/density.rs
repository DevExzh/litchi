//! Physical resolution stored in raster image headers.

/// Read the horizontal and vertical resolution in dots per inch from a PNG header.
#[must_use]
pub fn png_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
    let mut chunks = bytes.strip_prefix(b"\x89PNG\r\n\x1a\n")?;
    while chunks.len() >= 12 {
        let len = u32::from_be_bytes(chunks.get(..4)?.try_into().ok()?) as usize;
        let (kind, rest) = chunks.get(4..)?.split_at_checked(4)?;
        let (data, next) = rest.split_at_checked(len)?;
        match kind {
            b"pHYs" if data.len() == 9 && data[8] == 1 => {
                let x = u32::from_be_bytes(data[..4].try_into().ok()?);
                let y = u32::from_be_bytes(data[4..8].try_into().ok()?);
                return Some((f64::from(x) * 0.0254, f64::from(y) * 0.0254));
            },
            b"IDAT" | b"IEND" => break,
            _ => chunks = next.get(4..)?,
        }
    }
    None
}

/// Read the horizontal and vertical resolution in dots per inch from a BMP header.
#[must_use]
pub fn bmp_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
    let dib = bytes.strip_prefix(b"BM")?.get(12..)?;
    if u32::from_le_bytes(dib.get(..4)?.try_into().ok()?) < 40 {
        return None;
    }
    let x = i32::from_le_bytes(dib.get(24..28)?.try_into().ok()?);
    let y = i32::from_le_bytes(dib.get(28..32)?.try_into().ok()?);
    Some((f64::from(x) * 0.0254, f64::from(y) * 0.0254))
}

/// Read the horizontal and vertical resolution in dots per inch from a JPEG header.
#[must_use]
pub fn jpeg_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
    let mut rest = bytes.strip_prefix(&[0xff, 0xd8])?;
    while let Some(marker) = rest.strip_prefix(&[0xff]) {
        let (&kind, segment) = marker.split_first()?;
        match kind {
            0xff => {
                rest = marker;
                continue;
            },
            0xda | 0xd9 => break,
            0x01 | 0xd0..=0xd7 => {
                rest = segment;
                continue;
            },
            _ => {},
        }
        let len = u16::from_be_bytes(segment.get(..2)?.try_into().ok()?) as usize;
        let (data, next) = segment.split_at_checked(len)?;
        let data = data.get(2..)?;
        if kind == 0xe0 && data.starts_with(b"JFIF\0") {
            if let Some(factor) = match data.get(7)? {
                1 => Some(1.0),
                2 => Some(2.54),
                _ => None,
            } {
                let x = u16::from_be_bytes(data.get(8..10)?.try_into().ok()?);
                let y = u16::from_be_bytes(data.get(10..12)?.try_into().ok()?);
                if x != 0 && y != 0 {
                    return Some((f64::from(x) * factor, f64::from(y) * factor));
                }
            }
        } else if kind == 0xe1
            && let Some(dpi) = data.strip_prefix(b"Exif\0\0").and_then(tiff_dpi)
        {
            return Some(dpi);
        }
        rest = next;
    }
    None
}

/// Read the horizontal and vertical resolution in dots per inch from a TIFF header.
#[must_use]
pub fn tiff_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
    let little = match bytes.get(..4)? {
        b"II\x2a\0" => true,
        b"MM\0\x2a" => false,
        _ => return None,
    };
    let short = |b: &[u8]| {
        let raw = b.get(..2)?.try_into().ok()?;
        Some(if little {
            u16::from_le_bytes(raw)
        } else {
            u16::from_be_bytes(raw)
        })
    };
    let long = |b: &[u8]| {
        let raw = b.get(..4)?.try_into().ok()?;
        Some(if little {
            u32::from_le_bytes(raw)
        } else {
            u32::from_be_bytes(raw)
        })
    };
    let dir = bytes.get(long(bytes.get(4..)?)? as usize..)?;
    let (mut x, mut y, mut unit) = (None, None, 2);
    for e in dir
        .get(2..)?
        .get(..usize::from(short(dir)?) * 12)?
        .chunks_exact(12)
    {
        if long(&e[4..])? != 1 {
            continue;
        }
        match (short(e)?, short(&e[2..])?) {
            (tag @ (282 | 283), 5) => {
                let rational = bytes.get(long(&e[8..])? as usize..)?;
                let denominator = long(rational.get(4..)?)?;
                if denominator == 0 {
                    return None;
                }
                let value = f64::from(long(rational)?) / f64::from(denominator);
                if tag == 282 {
                    x = Some(value);
                } else {
                    y = Some(value);
                }
            },
            (296, 3) => unit = short(&e[8..])?,
            _ => {},
        }
    }
    let factor = match unit {
        2 => 1.0,
        3 => 2.54,
        _ => return None,
    };
    Some((x? * factor, y? * factor))
}
