//! Bounded local files and base64 data URIs for picture and media insertion.
#[cfg(any(feature = "xlsx", feature = "pptx"))]
pub(crate) mod dump;

use crate::{
    Code, Error, Result,
    transaction::{self, LimitKind},
};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;

#[cfg(any(
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xlsx"
))]
pub(super) fn read(
    src: &str,
    maximum: usize,
    format: FileFormat,
) -> Result<(Vec<u8>, Option<&str>)> {
    read_with_limits(src, maximum, format, false)
}

#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
pub(super) fn image(src: &str, maximum: usize, format: FileFormat) -> Result<Vec<u8>> {
    Ok(read_with_limits(src, maximum, format, true)?.0)
}

// Share file reads, the data URI grammar and the bounded decoder. A
// worksheet picture has a native image limit in addition to staging limits.
#[inline(never)]
fn read_with_limits(
    src: &str,
    maximum: usize,
    format: FileFormat,
    picture: bool,
) -> Result<(Vec<u8>, Option<&str>)> {
    let error = |code, reason: &'static str| {
        Error::new(code, reason)
            .with_format(format)
            .with_property_wire("src")
    };
    let check = |observed| {
        if observed <= maximum {
            return Ok(());
        }
        if format == FileFormat::Ods
            || (picture && matches!(format, FileFormat::Xlsx | FileFormat::Xlsb))
        {
            return Err(error(Code::InvalidValue, "the image is too large"));
        }
        Err(transaction::Error::Limit {
            kind: LimitKind::StagedBytes,
            observed,
            maximum,
        }
        .into())
    };
    let Some(data) = src.strip_prefix("data:") else {
        return Ok((super::picture_bytes(src, maximum, check)?, None));
    };
    let (header, payload) = data.split_once(',').ok_or_else(|| {
        error(
            Code::InvalidValue,
            "a data URI needs a comma before its payload",
        )
    })?;
    let header = header.strip_suffix(";base64").ok_or_else(|| {
        let code = if format == FileFormat::Odp {
            Code::InvalidValue
        } else {
            Code::UnsupportedCapability
        };
        error(code, "only base64 data URIs are accepted")
    })?;
    // Word budgets complete quanta before removing outer whitespace.
    // XLSX has already compacted ASCII whitespace in its owned source.
    let xlsx = picture && format == FileFormat::Xlsx;
    let data = if xlsx { payload } else { payload.trim() };
    let size = if picture && format == FileFormat::Docx {
        payload.len() / 4 * 3
    } else if xlsx && !data.len().is_multiple_of(4) {
        data.len().div_ceil(4) * 3
    } else {
        let padding = data.len() - data.trim_end_matches('=').len();
        (data.len() / 4 * 3).saturating_sub(padding.min(2))
    };
    check(size)?;
    let bytes = STANDARD
        .decode(data)
        .map_err(|_| error(Code::InvalidValue, "the data URI payload is not base64"))?;
    let media = header.split(';').next().filter(|v| !v.is_empty());
    Ok((bytes, media))
}

/// Word and PowerPoint can leave a frame empty for a core or extended
/// BMP header or unused alpha bytes. The OfficeArt codec returns an owned
/// PNG for these layouts. Keep a compatible BMP's file header for OOXML.
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(super) fn visible_bitmap(data: Vec<u8>, maximum: usize) -> Vec<u8> {
    if data.starts_with(b"BM")
        && let Some(std::borrow::Cow::Owned(png)) =
            litchi_imgconv::frame::office_bitmap(&data, maximum)
    {
        return png;
    }
    data
}

#[cfg(all(test, any(feature = "docx", feature = "pptx")))]
#[test]
fn bitmap_headers_and_reserved_alpha_for_office() {
    for (size, bpp) in [(12u32, 24u8), (40, 24), (56, 32), (124, 24)] {
        let offset = 14 + size;
        let mut data = vec![0; offset as usize + 4];
        data[..2].copy_from_slice(b"BM");
        data[2..6].copy_from_slice(&(offset + 4).to_le_bytes());
        data[10..14].copy_from_slice(&offset.to_le_bytes());
        data[14..18].copy_from_slice(&size.to_le_bytes());
        data[18] = 1;
        let step = if size == 12 { 2 } else { 4 };
        data[18 + step] = 1;
        data[18 + 2 * step] = 1;
        data[20 + 2 * step] = bpp;
        if size == 56 {
            data[30] = 3;
            data[54..70].copy_from_slice(&[0, 0, 255, 0, 0, 255, 0, 0, 255, 0, 0, 0, 0, 0, 0, 255]);
        }
        data[offset as usize + 2] = 255;
        let result = visible_bitmap(data.clone(), 4096);
        if size == 40 {
            assert_eq!(result, data);
        } else {
            assert!(result.starts_with(b"\x89PNG"), "{size}");
        }
    }
}
