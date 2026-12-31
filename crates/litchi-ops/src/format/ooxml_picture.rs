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

/// Load a user-supplied picture once and keep the caller's key for errors.
#[inline(never)]
pub(super) fn source(
    src: &str,
    maximum: usize,
    format: FileFormat,
    key: &str,
) -> Result<(Vec<u8>, &'static str, &'static str)> {
    let data = super::picture_source::image(src, maximum, format)
        .map_err(|error| error.with_property_wire(key))?;
    #[cfg(any(feature = "docx", feature = "pptx"))]
    let data = if matches!(format, FileFormat::Docx | FileFormat::Pptx) {
        super::picture_source::visible_bitmap(data, maximum)
    } else {
        data
    };
    // Word also supports metafiles and requires a longer raster signature.
    #[cfg(feature = "docx")]
    let raster = if format == FileFormat::Docx {
        litchi_docx::ImageFormat::detect_from_bytes(&data)
            .map(|kind| (kind.mime_type(), kind.extension()))
    } else {
        raster_type(&data)
    };
    #[cfg(not(feature = "docx"))]
    let raster = raster_type(&data);
    let (mime, ext) = raster
        .or_else(|| litchi_ooxml_common::picture::svg_type(&data))
        .ok_or_else(|| invalid_image(&data, format, key))?;
    Ok((data, mime, ext))
}

#[cold]
fn invalid_image(data: &[u8], format: FileFormat, key: &str) -> Error {
    use memchr::memmem::find;
    let (code, message) = if find(data, b"<!DOCTYPE").is_some() {
        (Code::InvalidValue, "SVG images with a DTD are not accepted")
    } else if format == FileFormat::Docx
        || data.windows(4).any(|tag| matches!(tag, b"<svg" | b":svg"))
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
    Error::new(code, message)
        .with_format(format)
        .with_property_wire(key)
}
