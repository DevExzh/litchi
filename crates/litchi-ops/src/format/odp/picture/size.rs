//! Physical source-image size for frame insertion and crop checks.
use super::super::Node;
use crate::{Code, Error, Result, format::odf_units::odf_length, value::Length};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_imgconv::density::{jpeg_dpi, png_dpi};
use litchi_odf_common::drawing::GraphicAttribute as Attr;

pub(in crate::format::odp) fn natural(bytes: &[u8], [w, h]: [u32; 2]) -> [i64; 2] {
    let (x, y) = png_dpi(bytes)
        .or_else(|| jpeg_dpi(bytes))
        .filter(|&(x, y)| x > 0. && y > 0.)
        .unwrap_or((96., 96.));
    let emu = |pixels: u32, dpi: f64| ((f64::from(pixels) * 914_400. / dpi).round() as i64).max(1);
    [emu(w, x), emu(h, y)]
}

pub(in crate::format::odp) fn geometry(
    [x, y, w, h]: [Option<String>; 4],
    [width, height]: [i64; 2],
) -> [String; 4] {
    let scale = |other: Option<&str>, a: i64, b: i64| {
        let n = other.and_then(|s| Length::parse(s).ok()).map_or(a, |len| {
            (len.emu() as f64 * a as f64 / b as f64).round() as i64
        });
        odf_length(Length::from_emu(n.max(1)))
    };
    let h = h.unwrap_or_else(|| scale(w.as_deref(), height, width));
    let w = w.unwrap_or_else(|| scale(Some(&h), width, height));
    [
        x.unwrap_or_else(|| "0cm".into()),
        y.unwrap_or_else(|| "0cm".into()),
        w,
        h,
    ]
}

// Bound both the ZIP sink and the amount of inline base64 copied.
// Unknown formats, external pictures and unreadable headers have no size.
pub(in crate::format::odp) fn existing(node: &Node<'_>) -> Option<[i64; 2]> {
    const HEADER: usize = 96 * 1024;
    let object = node.object()?;
    let file = node.file();
    let mut buf = vec![0; HEADER];
    let bytes = if let Some(href) = object.href().filter(|s| !s.is_empty()) {
        file.package().ok()?.picture_prefix(href, &mut buf)?
    } else {
        let raw = node
            .scene()
            .inline_picture(file.content_xml().ok()?, object)?;
        let encoded: Vec<_> = raw
            .iter()
            .copied()
            .take_while(|&b| b != b'<')
            .filter(|b| !b.is_ascii_whitespace())
            .take(HEADER / 3 * 4)
            .collect();
        let n = STANDARD.decode_slice(&encoded, &mut buf).ok()?;
        &buf[..n]
    };
    Some(natural(bytes, litchi_imgconv::frame::dimensions(bytes)?))
}

pub(in crate::format::odp) fn validate(changes: &[(Attr, String)], extent: [i64; 2]) -> Result<()> {
    let Some(edges) = changes
        .iter()
        .find(|(k, _)| *k == Attr::Clip)
        .and_then(|(_, raw)| super::super::crop::rectangle(raw))
    else {
        return Ok(());
    };
    let [l, t, r, b] = edges.map(|s| Length::parse(s).map_or(0, Length::emu));
    if l.saturating_add(r) >= extent[0] || t.saturating_add(b) >= extent[1] {
        return Err(Error::new(
            Code::InvalidValue,
            "opposite crop edges must leave some of the picture visible",
        ));
    }
    Ok(())
}
