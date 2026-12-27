//! An SVG image may only draw what it contains.
use quick_xml::events::{BytesStart, Event};

/// Whether well-formed SVG names nothing outside itself: neither in a link
/// attribute nor in a style sheet, and without content of its own that could,
/// as a script or a foreign document can.
pub(super) fn is_contained(data: &[u8]) -> bool {
    read(data).is_some()
}

fn read(data: &[u8]) -> Option<()> {
    let mut reader = quick_xml::Reader::from_reader(data);
    // The text of one element can come in pieces.
    let mut text = String::new();
    loop {
        match reader.read_event().ok()? {
            Event::Start(tag) | Event::Empty(tag) => {
                style(&text)?;
                text.clear();
                element(&tag)?;
            },
            Event::End(_) => {
                style(&text)?;
                text.clear();
            },
            Event::Text(part) => text += std::str::from_utf8(&part).ok()?,
            Event::CData(part) => text += std::str::from_utf8(&part).ok()?,
            Event::GeneralRef(name) => {
                let name = std::str::from_utf8(&name).ok()?;
                text += &quick_xml::escape::unescape(&format!("&{name};")).ok()?;
            },
            // An instruction can name a style sheet, and a DTD anything.
            Event::PI(_) | Event::DocType(_) => return None,
            Event::Eof => return Some(()),
            _ => {},
        }
    }
}

fn element(tag: &BytesStart<'_>) -> Option<()> {
    if matches!(tag.local_name().as_ref(), b"script" | b"foreignObject") {
        return None;
    }
    for attribute in tag.attributes() {
        let attribute = attribute.ok()?;
        let name = attribute.key;
        if name.as_namespace_binding().is_some() {
            continue;
        }
        let value = std::str::from_utf8(&attribute.value).ok()?;
        let value = quick_xml::escape::unescape(value).ok()?;
        let value = value.trim();
        let local = name.local_name();
        match local.as_ref() {
            // An event handler is a script.
            [b'o' | b'O', b'n' | b'N', ..] if name.prefix().is_none() => return None,
            b"href" | b"src" => target(value)?,
            b"base" => return None,
            // An animation could set a link later.
            b"attributeName" if value.rsplit(':').next() == Some("href") => return None,
            _ => style(value)?,
        }
    }
    Some(())
}

/// A target is a part of the image, or a raster image written out in full.
fn target(value: &str) -> Option<()> {
    let written = ["png", "jpeg", "jpg", "gif"].iter().any(|kind| {
        value
            .strip_prefix("data:image/")
            .and_then(|rest| rest.strip_prefix(kind))
            .is_some_and(|rest| rest.starts_with([';', ',']))
    });
    (value.is_empty() || value.starts_with('#') || written).then_some(())
}

/// Check what a style sheet could load. Names in ordinary text are caught as
/// well: they are rare, and the image then only takes the other way.
fn style(text: &str) -> Option<()> {
    let text = text.to_ascii_lowercase();
    if text.contains("@import") || text.contains("image-set(") || text.contains("src(") {
        return None;
    }
    // An escape could spell any of these names.
    if text.contains('\\') && text.contains(['(', '@']) {
        return None;
    }
    text.match_indices("url(").try_for_each(|(at, name)| {
        let value = text[at + name.len()..].trim_start();
        target(value.trim_start_matches(['"', '\'']).trim_start())
            .filter(|()| !value.starts_with(')'))
    })
}

#[cfg(test)]
mod tests {
    use super::is_contained;

    fn svg(inner: &str) -> bool {
        is_contained(
            format!(
                r#"<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="9" height="9">{inner}</svg>"#
            )
            .as_bytes(),
        )
    }

    #[test]
    fn references_inside_the_image_are_admitted() {
        for inner in [
            "",
            r##"<use href="#a"/><use xlink:href="#a"/>"##,
            r##"<rect fill="url(#g)" style="stroke:url( '#g' )"/>"##,
            "<style>.a{fill:url(#g);color:red}</style>",
            "<style><![CDATA[.a > .b {fill:url(\"#g\")}]]></style>",
            r#"<image href="data:image/png;base64,iVBORw0KGgo="/>"#,
            "<title>A picture (large)</title>",
        ] {
            assert!(svg(inner), "{inner}");
        }
    }

    #[test]
    fn event_handlers_are_not_admitted() {
        for name in ["onload", "ONLOAD", "onbegin"] {
            let root = format!(r#"<svg xmlns="http://www.w3.org/2000/svg" {name}="0"/>"#);
            assert!(!is_contained(root.as_bytes()), "{name}");
        }
        assert!(svg(r#"<g xmlns:x="urn:x" x:only="0" opacity="1"/>"#));
    }

    #[test]
    fn references_out_of_the_image_are_not() {
        for inner in [
            r#"<image href="file:///example.png"/>"#,
            r#"<image xlink:href="https://example.org/a.png"/>"#,
            r#"<image href="other.png"/>"#,
            r#"<image href="data:image/svg+xml,x"/>"#,
            r#"<a href="https://example.org"/>"#,
            r#"<rect fill="url(https://example.org/a.svg#g)"/>"#,
            r#"<rect style="fill:URL( 'a.svg#g')"/>"#,
            r#"<rect style="fill:&#117;rl(a.svg#g)"/>"#,
            r#"<rect style="fill:\75 rl(a.svg#g)"/>"#,
            "<style>@import 'a.css';</style>",
            "<style>@im&#112;ort 'a.css';</style>",
            "<style>@font-face{src:url(a.woff)}</style>",
            "<style><![CDATA[.a{fill:u]]><![CDATA[rl(a.svg)}]]></style>",
            r#"<?xml-stylesheet href="a.css"?>"#,
            "<script>1</script>",
            r#"<foreignObject><img xmlns="http://www.w3.org/1999/xhtml"/></foreignObject>"#,
            r#"<g onclick="0"/>"#,
            r#"<rect OnLoad=""/>"#,
            r#"<g xml:base="https://example.org/"/>"#,
            r##"<use href="#a"><set attributeName="href" to="a.svg"/></use>"##,
        ] {
            assert!(!svg(inner), "{inner}");
        }
    }
}
