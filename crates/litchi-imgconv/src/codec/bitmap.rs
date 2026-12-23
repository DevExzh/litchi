//! Bounded decoding of compressed raster files.
use super::{Limits, check_dimensions, parse};
use image::{DynamicImage, ImageReader};
use litchi_core::Result;
use std::io::Cursor;

pub(super) fn decode(bytes: &[u8], limits: &Limits) -> Result<DynamicImage> {
    let probe = ImageReader::new(Cursor::new(bytes))
        .with_guessed_format()
        .map_err(|error| parse(format!("failed to identify bitmap: {error}")))?;
    let (source_width, source_height) = probe
        .into_dimensions()
        .map_err(|error| parse(format!("failed to read bitmap dimensions: {error}")))?;
    check_dimensions(source_width, source_height, limits)?;
    let cursor = Cursor::new(bytes);
    let mut reader = ImageReader::new(cursor)
        .with_guessed_format()
        .map_err(|error| parse(format!("failed to identify bitmap: {error}")))?;
    let mut image_limits = image::Limits::default();
    image_limits.max_image_width = Some(limits.max_width);
    image_limits.max_image_height = Some(limits.max_height);
    image_limits.max_alloc = Some(
        limits
            .max_pixels
            .checked_mul(8)
            .ok_or_else(|| parse("pixel allocation limit overflows"))?,
    );
    reader.limits(image_limits);
    let image = reader
        .decode()
        .map_err(|error| parse(format!("failed to decode bitmap: {error}")))?;
    Ok(image)
}

/// Check that a compressed bitmap can be decoded within the given resource limits.
///
/// # Errors
/// Returns an error for unrecognised, oversized or undecodable data.
pub fn validate_bitmap(bytes: &[u8], limits: Limits) -> Result<()> {
    if bytes.len() > limits.max_encoded_bytes {
        return Err(parse("encoded bitmap exceeds the size limit"));
    }
    decode(bytes, &limits).map(drop)
}
