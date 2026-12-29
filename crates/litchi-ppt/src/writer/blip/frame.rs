//! Check bitmap framing without allocating or inflating a pixel buffer.
use super::Kind;
use crate::slide_order::Refusal;

/// Identify and check the framing of an embedded picture replacement.
///
/// # Errors
///
/// Returns a property refusal for an unsupported format or a damaged frame.
pub fn replacement_kind(data: &[u8]) -> Result<Kind, Refusal> {
    let (kind, valid) = match super::detect(data) {
        Some(Kind::Png) => (
            Kind::Png,
            litchi_odraw::image::png_frame_len(data).is_some(),
        ),
        Some(Kind::Jpeg) => (Kind::Jpeg, jpeg(data)),
        Some(Kind::Dib) => (Kind::Dib, bmp(data)),
        Some(Kind::Tiff) => (Kind::Tiff, tiff(data).is_some()),
        _ => {
            return Err(Refusal::UnsupportedElement {
                element: "src",
                reason: "PPT pictures support PNG, JPEG, BMP and TIFF sources",
            });
        },
    };
    valid.then_some(kind).ok_or(Refusal::InvalidElementValue {
        element: "src",
        reason: "the PNG, JPEG, BMP or TIFF picture is truncated or malformed",
    })
}

/// Check a standalone picture and borrow the bytes stored in its OfficeArt BLIP.
///
/// # Errors
///
/// Refuses unknown file types and incomplete bitmap or metafile headers.
pub fn picture_payload(data: &[u8]) -> Result<(Kind, &[u8]), Refusal> {
    let invalid = || Refusal::InvalidElementValue {
        element: "src",
        reason: "the picture has an incomplete metafile header",
    };
    match super::detect(data) {
        Some(Kind::Emf) => {
            if data.len() < 88 || !data.starts_with(&1u32.to_le_bytes()) {
                return Err(invalid());
            }
            Ok((Kind::Emf, data))
        },
        Some(Kind::Wmf) => {
            let body = if data.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a]) {
                data.get(22..).ok_or_else(invalid)?
            } else {
                data
            };
            if body.len() < 18 || !matches!(body, [1 | 2, 0, 9, 0, ..]) {
                return Err(invalid());
            }
            Ok((Kind::Wmf, body))
        },
        // PICT files have a 512-byte application header before the frame
        // rectangle and version opcode. OfficeArt starts at the size word.
        None if data
            .get(522..)
            .is_some_and(|b| matches!(b, [0x11, 1, ..] | [0, 0x11, 2, 0xff, ..])) =>
        {
            Ok((Kind::Pict, &data[512..]))
        },
        None if data
            .get(10..)
            .is_some_and(|b| matches!(b, [0x11, 1, ..] | [0, 0x11, 2, 0xff, ..])) =>
        {
            Ok((Kind::Pict, data))
        },
        None => Err(Refusal::UnsupportedElement {
            element: "src",
            reason: "use a PNG, JPEG, BMP, TIFF, EMF, WMF or PICT file for a PPT picture",
        }),
        _ => Ok((replacement_kind(data)?, super::bitmap_payload(data))),
    }
}

// SOF contains the dimensions. Skip length-delimited segments so an embedded
// thumbnail in APP1 cannot supply the frame or the end marker.
fn jpeg(data: &[u8]) -> bool {
    let mut bytes = &data[2..];
    let mut frame = false;
    while let Some(rest) = bytes.strip_prefix(&[0xff]) {
        bytes = rest;
        if bytes.first() == Some(&0xff) {
            continue;
        }
        let [tag, hi, lo, ..] = *bytes else {
            return false;
        };
        let n = usize::from(u16::from_be_bytes([hi, lo]));
        if n < 2 || n >= bytes.len() {
            return false;
        }
        let body = &bytes[3..1 + n];
        bytes = &bytes[1 + n..];
        match tag {
            0xc0..=0xcf if !matches!(tag, 0xc4 | 0xc8 | 0xcc) => {
                frame = body.len() >= 9
                    && body.len() == 6 + 3 * usize::from(body[5])
                    && body[1..3] != [0, 0]
                    && body[3..5] != [0, 0];
                if !frame {
                    return false;
                }
            },
            0xda => {
                return frame
                    && body.len() >= 6
                    && body.len() == 4 + 2 * usize::from(body[0])
                    && bytes.len() > 2
                    // Some cameras append padding or metadata after EOI.
                    && (bytes.ends_with(&[0xff, 0xd9]) || bytes[1..].windows(2).any(|w| w == [0xff,0xd9]));
            },
            _ => {},
        }
    }
    false
}

fn bmp(data: &[u8]) -> bool {
    if data.len() < 26 {
        return false;
    }
    let short = |i: usize| u16::from_le_bytes([data[i], data[i + 1]]);
    let word = |i: usize| u32::from(short(i)) | (u32::from(short(i + 2)) << 16);
    // A zero bfSize leaves the file length unspecified. Still bound the
    // pixel array against the actual input and check the row stride below.
    let size = match word(2) {
        0 => data.len(),
        n => n as usize,
    };
    let start = word(10) as usize;
    let header = word(14) as usize;
    if size > data.len() || start >= size || header > start.saturating_sub(14) {
        return false;
    }
    let (w, h, planes, bits, compression) = match header {
        12 => (
            u32::from(short(18)),
            u32::from(short(20)),
            short(22),
            short(24),
            0,
        ),
        40 | 52 | 56 | 108 | 124 if word(18) <= i32::MAX as u32 => (
            word(18),
            (word(22) as i32).unsigned_abs(),
            short(26),
            short(28),
            word(30),
        ),
        _ => return false,
    };
    if w == 0 || h == 0 || planes != 1 || !matches!(bits, 1 | 4 | 8 | 16 | 24 | 32) {
        return false;
    }
    let stride = (u64::from(w) * u64::from(bits)).div_ceil(32) * 4;
    let available = (size - start) as u64;
    match compression {
        0 | 3 | 6 => stride <= available / u64::from(h),
        1 | 2 => word(34) > 0 && u64::from(word(34)) <= available,
        _ => false,
    }
}

// Classic TIFF uses a four-byte offset to the first IFD. Check dimensions
// and strip or tile spans, including out-of-line arrays of SHORTs or LONGs.
fn tiff(data: &[u8]) -> Option<()> {
    let little = data[0] == b'I';
    let short = |b: &[u8]| {
        if little {
            u16::from_le_bytes([b[0], b[1]])
        } else {
            u16::from_be_bytes([b[0], b[1]])
        }
    };
    let word = |b: &[u8]| {
        if little {
            u32::from_le_bytes([b[0], b[1], b[2], b[3]])
        } else {
            u32::from_be_bytes([b[0], b[1], b[2], b[3]])
        }
    };
    let offset = word(data.get(4..8)?) as usize;
    if offset < 8 {
        return None;
    }
    let directory = data.get(offset..)?;
    let count = usize::from(short(directory.get(..2)?));
    let end = 2 + count * 12;
    directory.get(end..end + 4)?;
    let mut fields = [(&[][..], 0usize); 4];
    for entry in directory[2..end].as_chunks::<12>().0 {
        let index = match short(entry) {
            256 => 0,
            257 => 1,
            273 | 324 => 2,
            279 | 325 => 3,
            _ => continue,
        };
        let width = match short(&entry[2..]) {
            3 => 2,
            4 => 4,
            _ => return None,
        };
        let len = (word(&entry[4..]) as usize).checked_mul(width)?;
        if len == 0 {
            return None;
        }
        let value = &entry[8..];
        let bytes = if len > 4 {
            data.get(word(value) as usize..)?
        } else {
            value
        };
        fields[index] = (bytes.get(..len)?, width);
    }
    let value = |b: &[u8]| {
        if b.len() == 2 {
            u32::from(short(b))
        } else {
            word(b)
        }
    };
    let [w, h, (offsets, a), (sizes, b)] = fields;
    if w.1 == 0
        || h.1 == 0
        || value(w.0) == 0
        || value(h.0) == 0
        || a == 0
        || b == 0
        || offsets.len() / a != sizes.len() / b
    {
        return None;
    }
    for (start, size) in offsets.chunks_exact(a).zip(sizes.chunks_exact(b)) {
        let n = value(size) as usize;
        if n == 0 || (value(start) as usize).checked_add(n)? > data.len() {
            return None;
        }
    }
    Some(())
}
