//! Physical source-image size for frame insertion and crop checks.
use super::super::Node;
use crate::{Code, Error, Result, value::Length};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::drawing::GraphicAttribute as Attr;

pub(in crate::format::odp) use crate::format::odf_picture::{geometry, natural};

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
