//! Physical dimensions for axes whose RTF goal is absent. An image header
//! without an absolute density cannot turn a pixel count into a length.

use super::ratio;
use crate::{ImageType, Picture};

type Size = [Option<i32>; 2];

pub(super) fn size(p: &Picture<'_>) -> Size {
    let data = p.data();
    let pixels = match p.image_type {
        // Other mapping modes have device or logical units. Do not
        // guess how a reader will map those to a physical frame.
        ImageType::Wmf if !matches!(p.metafile_mode, Some(3 | 7 | 8)) => return [None, None],
        ImageType::Emf | ImageType::Wmf => {
            // The frame of an EMF and the suggested extents in isotropic
            // and anisotropic WMFs are in hundredths of a millimetre.
            return [p.width, p.height].map(|n| ratio(n?, 1440, 2540).filter(|v| *v > 0));
        },
        ImageType::Png => png(data),
        ImageType::Jpeg => jpeg(data),
        ImageType::Dib if !p.bitmap.windows_bitmap => dib(data),
        _ => None,
    };
    pixels.unwrap_or([None, None])
}

fn metric(pixels: i32, per_metre: i32) -> Option<i32> {
    // One inch is 127/5000 metre. Round once, in twips.
    if pixels <= 0 || per_metre <= 0 {
        return None;
    }
    let d = i64::from(per_metre) * 127;
    i32::try_from((i64::from(pixels) * 7_200_000 + d / 2) / d)
        .ok()
        .filter(|n| *n > 0)
}

fn dib(bytes: &[u8]) -> Option<Size> {
    let read = |at: usize| Some(i32::from_le_bytes(bytes.get(at..)?.first_chunk().copied()?));
    if read(0)? < 40 {
        return None;
    }
    Some([
        metric(read(4)?, read(24)?),
        metric(read(8)?.checked_abs()?, read(28)?),
    ])
}

fn png(bytes: &[u8]) -> Option<Size> {
    let mut chunks = bytes.strip_prefix(b"\x89PNG\r\n\x1a\n")?;
    let header = chunks.strip_prefix(b"\0\0\0\rIHDR")?;
    let read = |b: &[u8]| Some(i32::from_be_bytes(*b.first_chunk()?));
    let (w, h) = (read(header)?, read(header.get(4..)?)?);
    loop {
        let len = usize::try_from(read(chunks)?).ok()?;
        match chunks.get(4..8)? {
            b"IDAT" | b"IEND" => return None,
            b"pHYs" if len == 9 && chunks.get(16) == Some(&1) => {
                return Some([
                    metric(w, read(chunks.get(8..)?)?),
                    metric(h, read(chunks.get(12..)?)?),
                ]);
            },
            _ => chunks = chunks.get(len.checked_add(12)?..)?,
        }
    }
}

fn jpeg(data: &[u8]) -> Option<Size> {
    let short = |bytes: &[u8]| Some(i32::from(u16::from_be_bytes(*bytes.first_chunk()?)));
    let mut rest = data.strip_prefix(b"\xff\xd8")?;
    let mut density = None;
    loop {
        let [0xff, marker, body @ ..] = rest else {
            return None;
        };
        if *marker == 0xff {
            rest = rest.get(1..)?;
            continue;
        }
        let len = usize::try_from(short(body)?).ok()?;
        let segment = body.get(2..len)?;
        match marker {
            0xe0 if segment.starts_with(b"JFIF\0") => {
                let units = match segment.get(7)? {
                    1 => 1,
                    2 => 100,
                    _ => return None,
                };
                density = Some((units, short(segment.get(8..)?)?, short(segment.get(10..)?)?));
            },
            0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                let (units, x, y) = density?;
                let convert = |px, d| {
                    if units == 1 {
                        ratio(px, 1440, d).filter(|n| *n > 0)
                    } else {
                        metric(px, d * 100)
                    }
                };
                return Some([
                    convert(short(segment.get(3..)?)?, x),
                    convert(short(segment.get(1..)?)?, y),
                ]);
            },
            0xda | 0xd9 => return None,
            _ => {},
        }
        rest = body.get(len..)?;
    }
}
