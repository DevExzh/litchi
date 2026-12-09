//! Metafile BLIP payloads as standalone metafile files.
//!
//! A metafile BLIP ([MS-ODRAW] 2.2.24 to 2.2.26) stores its EMF, WMF or PICT
//! after an `OfficeArtMetafileHeader` ([MS-ODRAW] 2.2.31). The payload is
//! usually RFC 1950 (zlib) compressed, and a WMF payload has no placeable
//! header: the BLIP header's `rcBounds` and `ptSize` take its place, and a
//! PICT payload has no 512-byte file header. A file another application
//! opens needs them restored.

use std::borrow::Cow;

use flate2::{Decompress, FlushDecompress, Status};

use super::model::{Compression, Kind, LimitKind, Meta, MetaHeader};
use crate::{Error, Result};

/// The key that starts a placeable WMF header ([MS-WMF] 2.3.2.3).
const PLACEABLE_KEY: u32 = 0x9AC6_CDD7;
/// Length of the placeable WMF header ([MS-WMF] 2.3.2.3).
const PLACEABLE_LEN: usize = 22;
/// Length of the application header that starts a standalone PICT file.
const PICT_FILE_HEADER_LEN: usize = 512;
/// Length of a WMF `META_HEADER` ([MS-WMF] 2.3.2.2).
const STANDARD_HEADER_LEN: usize = 18;
const META_EOF: u16 = 0x0000;
const META_SETWINDOWORG: u16 = 0x020B;
const META_SETWINDOWEXT: u16 = 0x020C;
const EMU_PER_INCH: i64 = 914_400;
const TWIPS_PER_INCH: u16 = 1440;
/// Largest number of WMF records read while looking for the window.
const MAX_SCANNED_RECORDS: usize = 4096;
/// Largest DEFLATE expansion: one 258-byte match per bit pair, rounded up.
const MAX_DEFLATE_RATIO: usize = 1032;

impl<'data> Meta<'data> {
    /// Returns the metafile as a standalone file.
    ///
    /// A compressed payload is inflated; the inflated size must not exceed
    /// `max_bytes`. `cbSize` only sizes the output buffer: Office and
    /// LibreOffice read the whole compressed stream whatever it declares,
    /// and bytes after the end of the stream are ignored. A WMF without a
    /// placeable header ([MS-WMF] 2.3.2.3) gets one, framed by the window
    /// the metafile sets, by `rcBounds` when it sets none, or by `ptSize`
    /// in twips when the record has no bounds either. A PICT gets the
    /// 512-byte file header a standalone PICT file starts with, zero-filled
    /// as Apache POI writes it. An EMF and a WMF that already has a
    /// placeable header are returned as stored.
    ///
    /// # Errors
    ///
    /// Returns `Error::ImageLimitExceeded` with [`LimitKind::BlipBytes`]
    /// when the file would exceed `max_bytes`, and
    /// `Error::MalformedImage` when a compressed payload is not a complete
    /// zlib stream.
    pub fn file_data(&self, max_bytes: u32) -> Result<Cow<'data, [u8]>> {
        let header = self.header();
        let maximum = usize::try_from(max_bytes).unwrap_or(usize::MAX);
        if header.compression == Compression::Deflate {
            // Reserve the standalone header before decoding so the largest
            // metafile needs only one image-sized allocation.
            let prefix = match self.kind() {
                Kind::Wmf => PLACEABLE_LEN,
                Kind::Pict => PICT_FILE_HEADER_LEN,
                _ => 0,
            };
            let mut file = inflate(self.data(), &header, max_bytes, prefix)?;
            if self.kind() == Kind::Wmf && file[prefix..].starts_with(&PLACEABLE_KEY.to_le_bytes())
            {
                file.drain(..prefix);
            } else {
                if file.len() > maximum {
                    return Err(over_limit(file.len(), max_bytes));
                }
                if self.kind() == Kind::Wmf {
                    let placeable = placeable_header(&file[prefix..], &header);
                    file[..prefix].copy_from_slice(&placeable);
                }
            }
            return Ok(Cow::Owned(file));
        }
        let data = Cow::Borrowed(self.data());
        let prefix = match self.kind() {
            Kind::Wmf if !data.starts_with(&PLACEABLE_KEY.to_le_bytes()) => {
                placeable_header(&data, &header).to_vec()
            },
            Kind::Pict => vec![0; PICT_FILE_HEADER_LEN],
            _ => return Ok(data),
        };
        let total = data.len().saturating_add(prefix.len());
        if total > maximum {
            return Err(over_limit(total, max_bytes));
        }
        let mut file = Vec::with_capacity(total);
        file.extend_from_slice(&prefix);
        file.extend_from_slice(&data);
        Ok(Cow::Owned(file))
    }
}

fn over_limit(observed: usize, maximum: u32) -> Error {
    Error::ImageLimitExceeded {
        limit: LimitKind::BlipBytes,
        observed: u64::try_from(observed).unwrap_or(u64::MAX),
        maximum: u64::from(maximum),
    }
}

/// Inflates an RFC 1950 payload into at most `maximum` bytes.
fn inflate(data: &[u8], header: &MetaHeader, max_bytes: u32, prefix: usize) -> Result<Vec<u8>> {
    let maximum = usize::try_from(max_bytes).unwrap_or(usize::MAX);
    // One byte past the ceiling shows that the stream exceeds it.
    let ceiling = maximum.saturating_add(1);
    let declared = usize::try_from(header.size).unwrap_or(usize::MAX);
    let capacity = declared
        .saturating_add(1)
        .min(ceiling)
        .min(data.len().saturating_mul(MAX_DEFLATE_RATIO))
        .max(64);
    let mut output = Vec::with_capacity(capacity.saturating_add(prefix));
    output.resize(prefix, 0);
    let mut decoder = Decompress::new(true);
    loop {
        if output.len() == output.capacity() {
            let grow = output.capacity().min(ceiling - (output.len() - prefix));
            output.reserve_exact(grow);
        }
        let consumed = usize::try_from(decoder.total_in()).unwrap_or(usize::MAX);
        let input = data.get(consumed..).unwrap_or_default();
        let produced = output.len();
        let status = decoder
            .decompress_vec(input, &mut output, FlushDecompress::None)
            .map_err(|_error| Error::MalformedImage {
                reason: "compressed metafile payload is not a valid zlib stream",
            })?;
        if output.len() - prefix > maximum {
            return Err(over_limit(output.len() - prefix, max_bytes));
        }
        if status == Status::StreamEnd {
            return Ok(output);
        }
        // Without input left, a call that fills no room means the stream
        // stops before its end.
        if input.is_empty() && (output.len() == produced || output.len() < output.capacity()) {
            return Err(Error::MalformedImage {
                reason: "compressed metafile payload ends before its zlib stream does",
            });
        }
    }
}

/// A placeable header for a WMF stored without one.
fn placeable_header(wmf: &[u8], header: &MetaHeader) -> [u8; PLACEABLE_LEN] {
    let (left, top, right, bottom) = window(wmf)
        .or_else(|| record_bounds(header))
        .unwrap_or_else(|| extent_bounds(header));
    let width = i64::from(right) - i64::from(left);
    // Units per inch, so that the frame keeps the displayed size `ptSize`
    // gives; twips when it gives none.
    let inch = (header.extent.x > 0)
        .then(|| width * EMU_PER_INCH / i64::from(header.extent.x))
        .and_then(|inch| u16::try_from(inch).ok())
        .filter(|inch| *inch > 0)
        .unwrap_or(TWIPS_PER_INCH);
    let mut bytes = [0u8; PLACEABLE_LEN];
    bytes[0..4].copy_from_slice(&PLACEABLE_KEY.to_le_bytes());
    // `HWmf` (bytes 4..6) and `Reserved` (bytes 16..20) stay zero.
    for (index, value) in [left, top, right, bottom].into_iter().enumerate() {
        let at = 6 + 2 * index;
        bytes[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }
    bytes[14..16].copy_from_slice(&inch.to_le_bytes());
    let checksum = bytes[..20].chunks_exact(2).fold(0u16, |sum, pair| {
        sum ^ u16::from_le_bytes([pair[0], pair[1]])
    });
    bytes[20..22].copy_from_slice(&checksum.to_le_bytes());
    bytes
}

/// The window rectangle the metafile's first `META_SETWINDOWORG` and
/// `META_SETWINDOWEXT` records set, as left, top, right, bottom.
fn window(wmf: &[u8]) -> Option<(i16, i16, i16, i16)> {
    let header_words = usize::from(u16_at(wmf, 2)?);
    if !matches!(u16_at(wmf, 0), Some(1 | 2)) || header_words != STANDARD_HEADER_LEN / 2 {
        return None;
    }
    let mut offset = STANDARD_HEADER_LEN;
    let mut origin = (0i16, 0i16);
    let mut extent = None;
    for _ in 0..MAX_SCANNED_RECORDS {
        let words = usize::try_from(u32_at(wmf, offset)?).ok()?;
        let function = u16_at(wmf, offset + 4)?;
        match function {
            META_EOF => break,
            // Each record stores its y operand before its x operand.
            META_SETWINDOWORG => origin = (i16_at(wmf, offset + 8)?, i16_at(wmf, offset + 6)?),
            META_SETWINDOWEXT => {
                extent = Some((i16_at(wmf, offset + 8)?, i16_at(wmf, offset + 6)?));
                break;
            },
            _ => {},
        }
        if words < 3 {
            break;
        }
        offset = offset.checked_add(words.checked_mul(2)?)?;
    }
    let (width, height) = extent?;
    let right = i16::try_from(i32::from(origin.0) + i32::from(width)).ok()?;
    let bottom = i16::try_from(i32::from(origin.1) + i32::from(height)).ok()?;
    ordered(origin.0, origin.1, right, bottom)
}

/// `rcBounds`, when it is a non-empty rectangle in the 16-bit WMF range.
fn record_bounds(header: &MetaHeader) -> Option<(i16, i16, i16, i16)> {
    let bounds = header.bounds;
    let narrow = |value: i32| i16::try_from(value).ok();
    ordered(
        narrow(bounds.left)?,
        narrow(bounds.top)?,
        narrow(bounds.right)?,
        narrow(bounds.bottom)?,
    )
}

/// A frame at the origin of `ptSize` in twips, scaled into the 16-bit
/// range; one inch square when `ptSize` is empty.
fn extent_bounds(header: &MetaHeader) -> (i16, i16, i16, i16) {
    let twips = |emu: i32| i64::from(emu.max(0)) * i64::from(TWIPS_PER_INCH) / EMU_PER_INCH;
    let (mut width, mut height) = (twips(header.extent.x), twips(header.extent.y));
    if width <= 0 || height <= 0 {
        (width, height) = (i64::from(TWIPS_PER_INCH), i64::from(TWIPS_PER_INCH));
    }
    let largest = width.max(height);
    let limit = i64::from(i16::MAX);
    let fit = |value: i64| {
        let scaled = if largest > limit {
            value * limit / largest
        } else {
            value
        };
        i16::try_from(scaled.max(1)).unwrap_or(i16::MAX)
    };
    (0, 0, fit(width), fit(height))
}

fn ordered(left: i16, top: i16, right: i16, bottom: i16) -> Option<(i16, i16, i16, i16)> {
    let rectangle = (
        left.min(right),
        top.min(bottom),
        left.max(right),
        top.max(bottom),
    );
    (rectangle.0 != rectangle.2 && rectangle.1 != rectangle.3).then_some(rectangle)
}

fn u16_at(data: &[u8], offset: usize) -> Option<u16> {
    let bytes = data.get(offset..offset.checked_add(2)?)?;
    Some(u16::from_le_bytes([bytes[0], bytes[1]]))
}

fn i16_at(data: &[u8], offset: usize) -> Option<i16> {
    u16_at(data, offset).map(|value| i16::from_le_bytes(value.to_le_bytes()))
}

fn u32_at(data: &[u8], offset: usize) -> Option<u32> {
    let bytes = data.get(offset..offset.checked_add(4)?)?;
    Some(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}
