//! Namespace compatibility of ODS drawings.
use super::super::{DRAW, FO, STYLE, SVG, Span, TABLE, TEXT, XLINK};

static NAMESPACES: &[(&str, &str)] = &[
    ("draw", DRAW),
    ("svg", SVG),
    ("table", TABLE),
    ("xlink", XLINK),
    ("style", STYLE),
    ("fo", FO),
    ("text", TEXT),
    ("office", super::OFFICE),
];

// A legacy edit may update a literal attribute but cannot append a
// second spelling of an existing expanded name.
pub(in crate::advanced::sheet_features) fn has_alias(
    xml: &str,
    spans: &[Span],
    i: usize,
    key: &str,
) -> litchi_core::Result<bool> {
    let Some((prefix, local)) = key.split_once(':') else {
        return Ok(false);
    };
    let Some((_, uri)) = NAMESPACES.iter().find(|(p, _)| *p == prefix) else {
        return Ok(false);
    };
    Ok(crate::advanced::resolved_attribute(xml, spans, i, uri, local)?.is_some())
}

fn conventional(prefix: &str, value: &str) -> bool {
    NAMESPACES
        .iter()
        .all(|(p, uri)| (*p == prefix) == (*uri == value))
}

// Only namespace declarations can change the meaning of a writer
// prefix. Producers (including our own writer) can repeat the same
// binding on a local fragment without changing it.
/// Whether this content part uses conventional ODS drawing namespaces.
#[must_use]
pub fn standard_prefixes(xml: &str) -> bool {
    let mut rest = xml;
    while let Some(at) = rest.find("xmlns") {
        let Some(start) = rest[..at].rfind('<') else {
            rest = &rest[at + 5..];
            continue;
        };
        let mut reader = quick_xml::Reader::from_str(&rest[start..]);
        use quick_xml::events::Event;
        let Ok(Event::Start(tag) | Event::Empty(tag)) = reader.read_event() else {
            rest = &rest[at + 5..];
            continue;
        };
        for attr in tag.attributes().with_checks(false).flatten() {
            let raw = attr.key.as_ref();
            let prefix = if raw == b"xmlns" {
                ""
            } else if let Some(p) = raw.strip_prefix(b"xmlns:") {
                std::str::from_utf8(p).unwrap_or_default()
            } else {
                continue;
            };
            let Ok(uri) = attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
            else {
                return false;
            };
            if !conventional(prefix, &uri) {
                return false;
            }
        }
        let Ok(end) = usize::try_from(reader.buffer_position()) else {
            return false;
        };
        rest = &rest[(start + end).max(at + 5)..];
    }
    true
}
