//! Presentation pattern presets and embedded picture fill values.
use super::{Change, Code, Error, Result, invalid};

fn color(text: &str) -> Result<[u8; 3]> {
    let parsed = super::Color::parse(text, super::ColorContext::Drawing).map_err(|_| invalid())?;
    match parsed.base() {
        crate::value::Base::Rgb(c) if c.alpha() == 255 && parsed.transforms().is_empty() => {
            Ok([c.red(), c.green(), c.blue()])
        },
        _ => Err(Error::new(
            Code::UnsupportedProperty,
            "PPT patterns require two opaque RGB colors",
        )),
    }
}

pub(super) fn pattern(text: &str) -> Result<Change> {
    let mut parts = text.split(':');
    let name = parts.next().ok_or_else(invalid)?;
    let mask = if let Some(raw) = name.strip_prefix("mask=").filter(|s| s.len() == 16) {
        u64::from_str_radix(raw, 16)
            .map_err(|_| invalid())?
            .to_be_bytes()
    } else {
        Change::pattern_mask(name).ok_or_else(invalid)?
    };
    let fg = color(parts.next().unwrap_or("000000"))?;
    let bg = color(parts.next().unwrap_or("FFFFFF"))?;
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
    if path.is_empty() {
        return Err(invalid());
    }
    let bytes = super::super::write::picture::read(path, limit)?;
    if bytes.is_empty() {
        return Err(invalid());
    }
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

pub(in crate::format::ppt) fn format(
    mask: [u8; 8],
    [[r, g, b], [x, y, z]]: [[u8; 3]; 2],
) -> String {
    let name = Change::pattern_name(mask).map_or_else(
        || std::borrow::Cow::Owned(format!("mask={:016X}", u64::from_be_bytes(mask))),
        std::borrow::Cow::Borrowed,
    );
    format!("{name}:#{r:02X}{g:02X}{b:02X}:#{x:02X}{y:02X}{z:02X}")
}
