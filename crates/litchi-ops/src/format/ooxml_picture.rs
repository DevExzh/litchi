//! Input formats for DrawingML picture sources. Media posters and OLE
//! previews still use only the raster signature check.
use crate::{Code, Error, Result};
use litchi_core::FileFormat;

/// The image content type and file extension of `data`, by signature.
pub(crate) fn raster_type(data: &[u8]) -> Option<(&'static str, &'static str)> {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some(("image/png", "png"))
    } else if data.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(("image/jpeg", "jpeg"))
    } else if data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a") {
        Some(("image/gif", "gif"))
    } else if data.starts_with(b"BM") {
        Some(("image/bmp", "bmp"))
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        Some(("image/tiff", "tiff"))
    } else {
        None
    }
}

pub(crate) fn image_type(
    data: &[u8],
    format: FileFormat,
    key: &str,
) -> Result<(&'static str, &'static str)> {
    // Word has already checked its own raster signatures, which also
    // cover metafiles, before asking about a possible SVG.
    if format != FileFormat::Docx
        && let Some(raster) = raster_type(data)
    {
        return Ok(raster);
    }
    litchi_ooxml_common::picture::svg_type(data).ok_or_else(|| {
        use memchr::memmem::find;
        let (code, message) = if find(data, b"<!DOCTYPE").is_some() {
            (Code::InvalidValue, "SVG images with a DTD are not accepted")
        } else if format == FileFormat::Docx
            || find(data, b"<svg").is_some()
            || find(data, b":svg").is_some()
        {
            (
                Code::InvalidValue,
                "the picture source is neither a recognized image nor well-formed SVG without a DTD",
            )
        } else {
            (
                Code::UnsupportedCapability,
                "the picture is not a PNG, JPEG, GIF, BMP, TIFF or SVG image",
            )
        };
        Error::new(code, message).with_format(format).with_property_wire(key)
    })
}
