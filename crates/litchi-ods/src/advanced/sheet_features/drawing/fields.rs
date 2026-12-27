//! Resolve names for picture reads and classify content for drawing edits.
use super::super::{DRAW, FO, STYLE, SVG, Span, TABLE, TEXT, XLINK, invalid_error, tag_parts};
use crate::advanced::{resolved_attribute, root_namespace_bindings};
use litchi_core::Result;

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

fn parts(key: &str) -> Result<(&'static str, &str)> {
    let (prefix, local) = key
        .split_once(':')
        .ok_or_else(|| invalid_error("missing drawing namespace"))?;
    let (_, uri) = NAMESPACES
        .iter()
        .find(|(p, _)| *p == prefix)
        .ok_or_else(|| invalid_error("unknown drawing namespace"))?;
    Ok((uri, local))
}

pub(in crate::advanced::sheet_features) fn read(
    xml: &str,
    spans: &[Span],
    i: usize,
    key: &str,
) -> Result<Option<String>> {
    let (uri, local) = parts(key)?;
    let s = &spans[i];
    let tag = &xml[s.start..s.tag_end];
    if !tag.contains(local) {
        return Ok(None);
    }
    // The element was already resolved by the worksheet scan. A named
    // attribute with the very same prefix has that namespace too.
    if s.namespace.as_deref() == Some(uri)
        && let Some((prefix, _)) = key.split_once(':')
        && tag[1..]
            .strip_prefix(prefix)
            .is_some_and(|rest| rest.starts_with(':'))
        && let Some(value) = super::attribute(xml, s, key.as_bytes())?
    {
        return Ok(Some(value));
    }
    resolved_attribute(xml, spans, i, uri, local)
}

// Sibling frames share their ancestors' bindings. Resolve non-standard
// names with the full namespace reader, and check declarations on each
// frame separately so one frame's aliases cannot affect its neighbours.
#[derive(Default)]
pub(in crate::advanced::sheet_features) struct Scope {
    parent: Option<usize>,
    standard: bool,
    pub(in crate::advanced::sheet_features) graphics:
        Option<std::collections::BTreeMap<String, String>>,
}

fn conventional(prefix: &str, value: &str) -> bool {
    NAMESPACES
        .iter()
        .all(|(p, uri)| (*p == prefix) == (*uri == value))
}

// Only namespace declarations can change the meaning of a writer
// prefix. Producers (including our own writer) can repeat the same
// binding on a local fragment without changing it.
pub(crate) fn standard_prefixes(xml: &str) -> bool {
    let mut rest = xml;
    let (mut root, mut sheet) = (0u16, 0u16);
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
        if tag.local_name().as_ref() == b"table" {
            sheet = root;
        }
        // An inherited binding on a row or cell would be left behind
        // when its drawing moves to another cell.
        let local = matches!(
            tag.local_name().as_ref(),
            b"table-row"
                | b"table-cell"
                | b"covered-table-cell"
                | b"table-row-group"
                | b"table-rows"
                | b"table-header-rows"
        );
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
            if let Some(index) = NAMESPACES.iter().position(|(p, _)| *p == prefix) {
                let bit = 1 << index;
                match tag.local_name().as_ref() {
                    b"document-content" | b"document" => root |= bit,
                    b"table" => sheet |= bit,
                    _ if local && sheet & bit == 0 => return false,
                    _ => {},
                }
            }
        }
        let Ok(end) = usize::try_from(reader.buffer_position()) else {
            return false;
        };
        rest = &rest[(start + end).max(at + 5)..];
    }
    true
}

impl Scope {
    #[inline(never)]
    pub(in crate::advanced::sheet_features) fn attributes(
        &mut self,
        xml: &str,
        spans: &[Span],
        i: usize,
    ) -> Result<Vec<(String, String)>> {
        let span = &spans[i];
        if self.parent != span.parent {
            self.parent = span.parent;
            self.standard = true;
            let mut parent = self.parent;
            while let Some(at) = parent {
                let s = &spans[at];
                if xml[s.start..s.tag_end].contains("xmlns:")
                    && !root_namespace_bindings(xml, spans, at)
                        .is_ok_and(|bindings| bindings.iter().all(|(k, v)| conventional(k, v)))
                {
                    self.standard = false;
                    break;
                }
                parent = s.parent;
            }
        }
        let (_, mut fields, _) = tag_parts(&xml[span.start..span.tag_end])?;
        if !self.standard
            || fields.iter().any(|(k, v)| {
                k.strip_prefix("xmlns:")
                    .is_some_and(|p| !conventional(p, v))
            })
        {
            fields.clear();
            for key in [
                "draw:name",
                "draw:style-name",
                "svg:x",
                "svg:y",
                "svg:width",
                "svg:height",
                "table:end-cell-address",
            ] {
                if let Some(value) = read(xml, spans, i, key)? {
                    fields.push((key.into(), value));
                }
            }
        }
        Ok(fields)
    }
}

#[inline(never)]
pub(in crate::advanced::sheet_features) fn graphics(
    xml: &str,
    spans: &[Span],
) -> std::collections::BTreeMap<String, String> {
    let mut styles = std::collections::BTreeMap::new();
    for (i, s) in spans.iter().enumerate() {
        if super::is_element(s, STYLE, "style")
            && read(xml, spans, i, "style:family")
                .ok()
                .flatten()
                .as_deref()
                == Some("graphic")
            && let Some(name) = read(xml, spans, i, "style:name").ok().flatten()
            && let Some(child) = super::direct(spans, i, STYLE, "graphic-properties").first()
        {
            // Many shapes can reference a single automatic style.
            let mut attributes = Vec::new();
            for key in [
                "draw:fill",
                "draw:fill-color",
                "draw:stroke",
                "svg:stroke-color",
                "svg:stroke-width",
            ] {
                if let Ok(Some(value)) = read(xml, spans, *child, key) {
                    attributes.push((key.into(), value));
                }
            }
            styles.insert(
                name,
                super::super::render_tag("style:graphic-properties", &attributes, true),
            );
        }
    }
    styles
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sibling_frames_resolve_their_own_declarations() -> Result<()> {
        let xml = format!(
            r#"<draw:g xmlns:draw="{DRAW}" xmlns:svg="{SVG}">
            <draw:frame svg:width="1cm"/>
            <draw:frame xmlns:svg="urn:other" xmlns:v="{SVG}" svg:width="ignored" v:width="2cm"/>
            <draw:frame svg:width="3cm"/>
        </draw:g>"#
        );
        let spans = crate::advanced::scan(&xml)?;
        let mut scope = Scope::default();
        for i in 1..=3 {
            let fields = scope.attributes(&xml, &spans, i)?;
            let expected = format!("{i}cm");
            assert!(
                fields
                    .iter()
                    .any(|(k, v)| k == "svg:width" && v == &expected)
            );
        }
        Ok(())
    }
}
