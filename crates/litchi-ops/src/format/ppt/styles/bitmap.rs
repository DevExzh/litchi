//! Presentation pattern presets and embedded picture fill values.
use super::{Change, Code, Error, Result, invalid, paint};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_ppt::writer::PictureKind;

// Rows of an eight-pixel monochrome tile, most significant bit first.
static PATTERNS: &[(&str, [u8; 8])] = &[
    ("pct5", [0x80, 0, 8, 0, 0x20, 0, 0, 0]),
    ("pct10", [0x88, 0, 0x20, 0, 0x88, 0, 2, 0]),
    ("pct20", [0x88, 0x20, 0x88, 2, 0x88, 0x20, 0x88, 2]),
    ("pct25", [0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22]),
    ("pct30", [0xAA, 0x22, 0x88, 0x22, 0xAA, 0x22, 0x88, 0x22]),
    ("pct40", [0xAA, 0x55, 0xAA, 0x11, 0xAA, 0x55, 0xAA, 0x11]),
    ("pct50", [0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55]),
    ("pct60", [0x55, 0xAA, 0x55, 0xEE, 0x55, 0xAA, 0x55, 0xEE]),
    ("pct70", [0x55, 0xDD, 0x77, 0xDD, 0x55, 0xDD, 0x77, 0xDD]),
    ("pct75", [0x77, 0xdd, 0x77, 0xdd, 0x77, 0xdd, 0x77, 0xdd]),
    ("pct80", [0x77, 0xDF, 0x77, 0xFD, 0x77, 0xDF, 0x77, 0xFD]),
    ("pct90", [0x77, 0xFF, 0xDF, 0xFF, 0x77, 0xFF, 0xFD, 0xFF]),
    ("horz", [255, 0, 0, 0, 255, 0, 0, 0]),
    ("vert", [0x88; 8]),
    ("cross", [255, 0x88, 0x88, 0x88, 255, 0x88, 0x88, 0x88]),
    ("dnDiag", [0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11]),
    ("upDiag", [0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88]),
    (
        "diagCross",
        [0x88, 0x55, 0x22, 0x55, 0x88, 0x55, 0x22, 0x55],
    ),
    ("smCheck", [0xcc, 0xcc, 0x33, 0x33, 0xcc, 0xcc, 0x33, 0x33]),
    ("lgCheck", [0xf0, 0xf0, 0xf0, 0xf0, 0x0f, 0x0f, 0x0f, 0x0f]),
];

pub(super) fn pattern(text: &str) -> Result<Change> {
    let mut parts = text.split(':');
    let name = parts.next().ok_or_else(invalid)?;
    let mask = if let Some(raw) = name.strip_prefix("mask=").filter(|s| s.len() == 16) {
        u64::from_str_radix(raw, 16)
            .map_err(|_| invalid())?
            .to_be_bytes()
    } else {
        PATTERNS
            .iter()
            .find(|(n, _)| n.eq_ignore_ascii_case(name))
            .ok_or_else(|| Error::new(Code::UnsupportedProperty, "unknown PPT bitmap pattern"))?
            .1
    };
    let fg = paint(parts.next().unwrap_or("000000"))?.ok_or_else(invalid)?;
    let bg = paint(parts.next().unwrap_or("FFFFFF"))?.ok_or_else(invalid)?;
    if parts.next().is_some() {
        return Err(invalid());
    }
    Ok(Change::Pattern(mask, [fg, bg]))
}

pub(super) fn image(text: &str, limit: usize) -> Result<Change> {
    let (path, tiled) = if let Some(src) = text
        .strip_prefix("tile:")
        .or_else(|| text.strip_prefix("texture:"))
    {
        (src, true)
    } else {
        (text.strip_prefix("stretch:").unwrap_or(text), false)
    };
    let bytes = super::super::write::picture::read(path, limit)?;
    Change::image_fill(&bytes, tiled).map_err(|e| match e {
        litchi_ppt::slide_order::Refusal::UnsupportedElement { reason, .. } => {
            Error::new(Code::UnsupportedProperty, reason)
        },
        litchi_ppt::slide_order::Refusal::InvalidElementValue { reason, .. } => {
            Error::new(Code::InvalidValue, reason)
        },
        _ => invalid(),
    })
}

pub(in crate::format::ppt) fn format(fill: &Change, key: &str) -> Option<String> {
    match (key, fill) {
        ("pattern", Change::Pattern(mask, [[r, g, b], [x, y, z]])) => {
            let name = PATTERNS.iter().find(|(_, m)| m == mask).map_or_else(
                || format!("mask={:016X}", u64::from_be_bytes(*mask)),
                |(n, _)| n.to_string(),
            );
            Some(format!(
                "{name}:#{r:02X}{g:02X}{b:02X}:#{x:02X}{y:02X}{z:02X}"
            ))
        },
        ("image", Change::Image { tiled, kind, data }) => {
            let bmp;
            let (mime, bytes) = match kind {
                PictureKind::Dib => {
                    bmp = crate::format::bitmap::bmp(data)?;
                    ("bmp", bmp.as_slice())
                },
                PictureKind::Png => ("png", data.as_ref()),
                PictureKind::Jpeg | PictureKind::CmykJpeg => ("jpeg", data.as_ref()),
                PictureKind::Tiff => ("tiff", data.as_ref()),
                _ => return None,
            };
            let mode = if *tiled { "tile:" } else { "" };
            let mut value = format!("{mode}data:image/{mime};base64,");
            STANDARD.encode_string(bytes, &mut value);
            Some(value)
        },
        _ => None,
    }
}
