//! Intrinsic raster extents for pictures without RTF goal dimensions.
use super::super::model::{ImageData, ImageKind};
use crate::Result;
use crate::report::{Category, Location, Reason, Recorder};
use std::io::Cursor;

const EMU_PER_INCH: f64 = 914_400.0;
const DEFAULT_DPI: u16 = 96;

pub(super) fn extent(
    pic: &litchi_rtf::raw::Picture<'_>,
    image: &ImageData,
    rec: &mut Recorder<'_>,
) -> Result<(i64, i64)> {
    let format = match image.kind {
        ImageKind::Png => Some(image::ImageFormat::Png),
        ImageKind::Jpeg => Some(image::ImageFormat::Jpeg),
        ImageKind::Bmp => Some(image::ImageFormat::Bmp),
        ImageKind::Gif => Some(image::ImageFormat::Gif),
        ImageKind::Tiff => Some(image::ImageFormat::Tiff),
        _ => None,
    };
    // A zero (or invalid negative) goal requests the natural size on
    // that axis. The other axis may still have a usable explicit goal.
    let width = pic.goal_width.filter(|&v| v > 0);
    let height = pic.goal_height.filter(|&v| v > 0);
    let needs_size = width.is_none() || height.is_none();
    let mut intrinsic = None;
    if let Some(format) = format
        && needs_size
    {
        let dims = image::ImageReader::with_format(Cursor::new(&image.bytes), format)
            .into_dimensions()
            .ok();
        if dims.is_none() {
            rec.degraded(Category::Images, Location::Document, Reason::Approximated)?;
        }
        let dpi = match format {
            image::ImageFormat::Png => png_dpi(&image.bytes),
            image::ImageFormat::Jpeg => jpeg_dpi(&image.bytes),
            image::ImageFormat::Tiff => tiff_dpi(&image.bytes),
            image::ImageFormat::Bmp => bmp_dpi(&image.bytes),
            _ => None,
        }
        .filter(|(x, y)| *x > 0.0 && *y > 0.0);
        if dpi.is_none() {
            rec.degraded(
                Category::Images,
                Location::Document,
                Reason::AssumedImageDpi { dpi: DEFAULT_DPI },
            )?;
        }
        let (x, y) = dpi.unwrap_or((f64::from(DEFAULT_DPI), f64::from(DEFAULT_DPI)));
        let emu = |pixels: Option<u32>, declared: Option<i32>, dpi: f64| {
            pixels
                .or_else(|| declared.and_then(|v| u32::try_from(v).ok()))
                .filter(|&v| v > 0)
                .map_or(914400, |v| {
                    (f64::from(v) * EMU_PER_INCH / dpi).round() as i64
                })
        };
        intrinsic = Some((
            emu(dims.map(|v| v.0), pic.width, x),
            emu(dims.map(|v| v.1), pic.height, y),
        ));
    } else if needs_size {
        rec.degraded(Category::Images, Location::Document, Reason::Approximated)?;
    }
    let axis =
        |goal: Option<i32>, natural: Option<i32>, physical: Option<i64>, scale: Option<i32>| {
            goal.map(|v| i64::from(v) * 635)
                .or(physical)
                .unwrap_or_else(|| i64::from(natural.filter(|&v| v > 0).unwrap_or(1440)) * 635)
                .saturating_mul(i64::from(scale.unwrap_or(100)))
                .div_euclid(100)
                .max(1)
        };
    Ok((
        axis(width, pic.width, intrinsic.map(|v| v.0), pic.scale_x),
        axis(height, pic.height, intrinsic.map(|v| v.1), pic.scale_y),
    ))
}

fn png_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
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

fn bmp_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
    let dib = bytes.strip_prefix(b"BM")?.get(12..)?;
    if u32::from_le_bytes(dib.get(..4)?.try_into().ok()?) < 40 {
        return None;
    }
    let x = i32::from_le_bytes(dib.get(24..28)?.try_into().ok()?);
    let y = i32::from_le_bytes(dib.get(28..32)?.try_into().ok()?);
    Some((f64::from(x) * 0.0254, f64::from(y) * 0.0254))
}

fn jpeg_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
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

fn tiff_dpi(bytes: &[u8]) -> Option<(f64, f64)> {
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
