//! Namespace bindings inherited by an annotation fragment.
use super::{Body, Node, Ns, Range, xml};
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

impl<'a> Node<'a> {
    /// Add a namespace for new attributes without changing any existing
    /// element or attribute that uses the preferred prefix.
    pub(super) fn attribute_prefixes(self, out: &mut String, ns: Ns) -> Cow<'a, xml::Prefixes> {
        let p = self.body().prefixes();
        let prefix = p.prefix(ns);
        if self.bound(ns, prefix) {
            return Cow::Borrowed(p);
        }
        let mut fresh = prefix.to_owned();
        while self
            .body()
            .binding(self.range().start + 1, &fresh)
            .is_some()
        {
            fresh.push('_');
        }
        declare(out, &fresh, ns.uri());
        if fresh == prefix {
            Cow::Borrowed(p)
        } else {
            Cow::Owned(p.with_prefix(ns, &fresh))
        }
    }

    pub(super) fn comment_name(self) -> Option<Cow<'a, str>> {
        self.body().marker_name(self.start_tag())
    }
}

impl<'a> Body<'a> {
    pub(super) fn marker_name(self, tag: &'a str) -> Option<Cow<'a, str>> {
        let element = xml::tag_name(tag).split_once(':').map(|q| q.0);
        xml::attributes(tag).find_map(|(key, value)| {
            let prefix = key.strip_suffix(":name")?;
            // The element's own prefix is already known to be office.
            let office = Some(prefix) == element
                || self
                    .binding(
                        tag.as_ptr() as usize - self.content().as_ptr() as usize + 1,
                        prefix,
                    )
                    .is_some_and(|(_, uri)| uri == Ns::Office.uri());
            office.then(|| xml::unescape(value))
        })
    }

    pub(in crate::body) fn comment_element(self, at: usize, name: &[u8]) -> Option<(Ns, &[u8])> {
        let local = xml::tag_name_local(name);
        let prefix = std::str::from_utf8(name)
            .ok()?
            .split_once(':')
            .map_or("", |q| q.0);
        let Some((_, uri)) = self.binding(at + 1, prefix) else {
            return self.prefixes().resolve(name);
        };
        Ns::ALL
            .into_iter()
            .find(|n| n.uri() == uri)
            .map(|ns| (ns, local))
    }
}

impl Node<'_> {
    /// A text replacement removes the wrappers around kept markers.
    pub(in crate::body) fn keep_element(self, out: &mut String, range: Range<usize>) {
        let raw = &self.body().content()[range.clone()];
        if matches!(
            xml::tag_name_local(xml::tag_name(raw).as_bytes()),
            b"annotation" | b"annotation-end"
        ) {
            let mut marker = raw.to_owned();
            let dest = Destination {
                at: self.range().start + 1,
                copy: None,
            };
            dest.carry(self.body(), range, &mut marker);
            out.push_str(&marker);
        } else {
            out.push_str(raw);
        }
    }
}
