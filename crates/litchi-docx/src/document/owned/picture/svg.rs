//! What a new SVG picture needs from its image: whether the bytes are one,
//! its size, and the raster image older readers show.

use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};

use super::EMUS_PER_PIXEL;

const NAMESPACE: &[u8] = b"http://www.w3.org/2000/svg";

/// A transparent PNG of one pixel.
pub(super) const TRANSPARENT_PNG: &[u8] = b"\x89PNG\x0d\x0a\x1a\x0a\x00\x00\x00\x0dIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\x0bIDATx\xdac`\x00\x02\x00\x00\x05\x00\x01\xe9\xfa\xdc\xd8\x00\x00\x00\x00IEND\xaeB`\x82";

/// The size of the SVG image `data` in EMUs, from its `width` and `height`
/// or its `viewBox`; `None` for bytes that are not an SVG image a package can
/// hold, and `Some(None)` for one that states no size.
pub(super) fn size(data: &[u8]) -> Option<Option<(i64, i64)>> {
    // The package takes only well-formed XML without a DTD.
    let limits = xml_minifier::audit::Limits::default();
    let _report = xml_minifier::audit::verify_source(data, limits).ok()?;
    let mut reader = NsReader::from_reader(data);
    loop {
        let (namespace, event) = reader.read_resolved_event().ok()?;
        match event {
            Event::Start(root) | Event::Empty(root) => {
                if namespace != ResolveResult::Bound(Namespace(NAMESPACE))
                    || root.local_name().as_ref() != b"svg"
                {
                    return None;
                }
                let read = |name: &str| {
                    let value = root.try_get_attribute(name).ok()??.value;
                    String::from_utf8(value.into_owned()).ok()
                };
                let side = |name| length(&read(name)?);
                if let (Some(width), Some(height)) = (side("width"), side("height")) {
                    return Some(Some((width, height)));
                }
                let view = read("viewBox").and_then(|view| {
                    let mut sides = view
                        .split(|c: char| c == ',' || c.is_ascii_whitespace())
                        .filter(|part| !part.is_empty())
                        .skip(2)
                        .map(length);
                    Some((sides.next()??, sides.next()??))
                });
                return Some(view);
            },
            Event::Eof => return None,
            Event::Text(text) if !text.as_ref().trim_ascii().is_empty() => return None,
            _ => {},
        }
    }
}

/// An absolute SVG length in EMUs; `None` for a relative or invalid one.
fn length(value: &str) -> Option<i64> {
    let value = value.trim();
    let unit = value.trim_start_matches(|c: char| !c.is_ascii_alphabetic() && c != '%');
    let number: f64 = value[..value.len() - unit.len()].trim().parse().ok()?;
    let scale = match unit {
        "" | "px" => EMUS_PER_PIXEL as f64,
        "pt" => 12_700.0,
        "pc" => 152_400.0,
        "in" => 914_400.0,
        "cm" => 360_000.0,
        "mm" => 36_000.0,
        _ => return None,
    };
    let emus = (number * scale).round();
    // The caller checks the largest extent.
    (1.0..1e15).contains(&emus).then_some(emus as i64)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sizes_come_from_the_sides_or_the_view_box() {
        let svg = |attributes: &str| {
            format!(
                r#"<?xml version="1.0"?><!-- c --><svg xmlns="http://www.w3.org/2000/svg" {attributes}/>"#
            )
        };
        let read = |attributes: &str| size(svg(attributes).as_bytes());
        assert_eq!(
            read(r#"width="2in" height="25.4mm""#),
            Some(Some((1_828_800, 914_400)))
        );
        assert_eq!(
            read(r#"width="100%" height="1" viewBox="0 0 10,20""#),
            Some(Some((95_250, 190_500)))
        );
        assert_eq!(read(""), Some(None));
        assert_eq!(size(b"<svg/>"), None);
        assert_eq!(size(b"plain"), None);
    }
}
