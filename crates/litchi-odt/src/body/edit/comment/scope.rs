//! Namespace bindings inherited by an annotation fragment.
use super::{Body, Range, xml};
use quick_xml::events::Event;
use std::borrow::Cow;

impl<'a> Body<'a> {
    pub(super) fn binding(self, at: usize, prefix: &str) -> Option<(usize, Cow<'a, str>)> {
        let xml = self.content();
        self.tree()
            .annotation_bindings
            .get_or_init(|| crate::body::links::Bindings::read(xml, None))
            .binding(xml, at, prefix)
    }
}

pub(super) fn declare(out: &mut String, prefix: &str, uri: &str) {
    out.push_str(" xmlns");
    if !prefix.is_empty() {
        out.push(':');
        out.push_str(prefix);
    }
    out.push_str("=\"");
    xml::escape_into(out, uri);
    out.push('"');
}

/// The innermost surviving scope in a copied block comes from the original
/// XML. Everything outside that block comes from the insertion point.
pub(super) struct Destination {
    pub at: usize,
    pub copy: Option<(usize, usize)>,
}

impl Destination {
    fn binding<'a>(&self, body: Body<'a>, prefix: &str) -> Cow<'a, str> {
        let here = body.binding(self.at, prefix);
        if let Some((start, dest)) = self.copy
            && here.as_ref().is_none_or(|(pos, _)| *pos < start)
        {
            return body
                .binding(dest, prefix)
                .map(|(_, uri)| uri)
                .unwrap_or_default();
        }
        here.map(|(_, uri)| uri).unwrap_or_default()
    }

    /// Both markers may carry producer-specific attributes and descendants.
    /// Leave declarations inside the fragment in place, even when a nested
    /// element shadows a prefix also used elsewhere in the fragment.
    pub(super) fn carry(&self, body: Body<'_>, range: Range<usize>, marker: &mut String) {
        if self.at == range.start && self.copy.is_none() {
            return;
        }
        let source = &body.content()[range.clone()];
        let mut reader = quick_xml::Reader::from_str(source);
        let mut used = std::collections::HashSet::new();
        let mut declarations = String::new();
        while let Ok(event) = reader.read_event() {
            let tag = match event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::Eof => break,
                _ => continue,
            };
            let pos = tag.as_ptr() as usize - source.as_ptr() as usize - 1;
            let Some(end) = xml::tag_end(source.as_bytes(), pos) else {
                break;
            };
            // A simultaneous reparenting can remove an attribute from
            // the opening tag. Inspect that tag as it will be published.
            let raw = if pos == 0 {
                &marker[..xml::tag_end(marker.as_bytes(), 0).unwrap_or(marker.len())]
            } else {
                &source[pos..end]
            };
            let name = xml::tag_name(raw);
            let prefix = name.split_once(':').map_or("", |(p, _)| p);
            let attributes = xml::attributes(raw).filter_map(|(key, _)| {
                let (prefix, _) = key.split_once(':')?;
                (prefix != "xmlns").then_some(prefix)
            });
            for prefix in std::iter::once(prefix).chain(attributes) {
                if prefix == "xml" || used.contains(prefix) {
                    continue;
                }
                let binding = body.binding(range.start + pos + 1, prefix);
                if binding.as_ref().is_some_and(|(at, _)| *at >= range.start) {
                    continue;
                }
                used.insert(prefix);
                let uri = binding.map(|(_, uri)| uri).unwrap_or_default();
                if uri != self.binding(body, prefix) && (prefix.is_empty() || !uri.is_empty()) {
                    declare(&mut declarations, prefix, &uri);
                }
            }
        }
        marker.insert_str(1 + xml::tag_name(marker).len(), &declarations);
    }
}
