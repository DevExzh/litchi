//! BMP files and packed OfficeArt DIBs used by inline Word pictures.

use crate::dib::{Compression, Dib, HeaderKind};
use std::borrow::Cow;

pub(super) fn prepare(data: &[u8], maximum: usize) -> Option<Cow<'_, [u8]>> {
    let bare = if data.starts_with(b"BM") {
        data.get(14..)?
    } else {
        data
    };
    let header = u32::from_le_bytes(bare.get(..4)?.try_into().ok()?) as usize;

    // V2 and V3 end after the RGB or RGBA masks. Expand just the header
    // to V4 so the shared DIB parser validates the masks and palette.
    // OS/2 2.x shares the first 40 bytes for RGB, RLE8 and RLE4. Its
    // additional fields are not masks and compression 3 is Huffman 1D.
    let expanded;
    let packed = if matches!(header, 52 | 56 | 64) {
        let keep = if header == 64 {
            if u32::from_le_bytes(bare.get(16..20)?.try_into().ok()?) > 2 {
                return None;
            }
            40
        } else {
            header
        };
        let tail = bare.get(header..)?;
        let mut bytes = Vec::with_capacity(108 + tail.len());
        bytes.extend_from_slice(&bare[..keep]);
        bytes[..4].copy_from_slice(&108u32.to_le_bytes());
        bytes.resize(108, 0);
        bytes.extend_from_slice(tail);
        expanded = bytes;
        expanded.as_slice()
    } else {
        bare
    };
    let mut dib = Dib::parse(packed, Default::default()).ok()?;
    if bare.len() != data.len() {
        let offset = u32::from_le_bytes(data.get(10..14)?.try_into().ok()?) as usize;
        let extra = packed.len() - bare.len();
        let start = offset.checked_sub(14)?.checked_add(extra)?;
        if start != dib.bitmap_info().len() {
            // A file may pad the space after its palette. A packed DIB
            // has no pixel offset, so decode from the actual split.
            let (info, bits) = packed.split_at_checked(start)?;
            dib = Dib::parse_parts(info, bits, Default::default(), Default::default()).ok()?;
            return encode(&dib, maximum);
        }
    }
    // Word opens other DIBs but can leave the frame blank.
    let info = dib.info();
    let supported = match (info.compression, info.bit_count) {
        (Compression::Rgb, 1 | 4 | 8) | (Compression::Rle8, 8) => true,
        (Compression::Rgb, 16 | 24) => info.palette_entries == 0,
        (Compression::Bitfields, 16) => {
            info.palette_entries == 0
                && matches!(
                    info.masks,
                    [0x7c00, 0x03e0, 0x001f, 0] | [0xf800, 0x07e0, 0x001f, 0]
                )
        },
        _ => false,
    };
    if supported
        && info.header == HeaderKind::Info
        && !info.top_down
        && info.tolerances == Default::default()
    {
        return Some(Cow::Borrowed(bare));
    }
    encode(&dib, maximum)
}

fn encode(dib: &Dib<'_>, maximum: usize) -> Option<Cow<'static, [u8]>> {
    let mut image = dib.to_dynamic_image().ok()?;
    // Some producers declare an alpha mask but leave the entire plane
    // unused. A single nonzero value makes every alpha sample meaningful.
    if dib.info().masks[3] != 0
        && let Some(rgba) = image.as_mut_rgba8()
        && rgba.pixels().all(|p| p[3] == 0)
    {
        for pixel in rgba.pixels_mut() {
            pixel[3] = 255;
        }
    }
    super::as_png(&image, maximum)
}
