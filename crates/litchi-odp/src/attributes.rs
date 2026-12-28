//! Namespace-aware attribute edits on source tags. Only the selected value or
//! attribute changes, including when the producer chose a different prefix.
use crate::scene::parts::{raw_attributes, unescape};
use litchi_odf_common::drawing::style::escape_attribute;
use quick_xml::{Reader, events::Event};

#[derive(Default)]
pub(crate) struct Bindings<'a>(pub(crate) Vec<(&'a str, &'a str)>);

impl<'a> Bindings<'a> {
    pub(crate) fn from_map(map: &'a std::collections::BTreeMap<String, String>) -> Self {
        Self(map.iter().map(|(p, u)| (p.as_str(), u.as_str())).collect())
    }

    pub(crate) fn enter(&mut self, raw: &'a str) -> usize {
        let mark = self.0.len();
        if raw.contains("xmlns") {
            for (key, uri) in raw_attributes(&raw.as_bytes()[1..]) {
                if let Some(prefix) = key.strip_prefix(b"xmlns:") {
                    self.0.push((
                        std::str::from_utf8(prefix).unwrap(),
                        std::str::from_utf8(uri).unwrap(),
                    ));
                } else if key == b"xmlns" {
                    self.0.push(("", std::str::from_utf8(uri).unwrap()));
                }
            }
        }
        mark
    }

    pub(crate) fn uri(&self, prefix: &str) -> Option<&str> {
        self.0
            .iter()
            .rev()
            .find(|(p, _)| *p == prefix)
            .map(|(_, uri)| *uri)
    }

    /// Names used on a tag can inherit their prefixes from its old parent.
    /// Remember those names while a link moves under its own descendants.
    pub(crate) fn inherited(&self, tag: &str) -> Vec<(String, String)> {
        let mut local = Bindings::default();
        local.enter(tag);
        let mut names = Vec::new();
        let first = tag[1..]
            .split([' ', '\r', '\n', '\t', '>', '/'])
            .next()
            .unwrap_or_default();
        let element = first.split_once(':').map_or("", |(prefix, _)| prefix);
        let attributes = raw_attributes(&tag.as_bytes()[1..]).filter_map(|(k, _)| {
            std::str::from_utf8(k)
                .ok()?
                .split_once(':')
                .map(|(prefix, _)| prefix)
        });
        for prefix in std::iter::once(element).chain(attributes) {
            if prefix != "xmlns"
                && local.uri(prefix).is_none()
                && let Some(uri) = self.uri(prefix)
                && !names.iter().any(|(key, _)| key == prefix)
            {
                names.push((prefix.to_owned(), uri.to_owned()));
            }
        }
        names
    }

    pub(crate) fn prefix_for(&self, uri: &str) -> Option<&'a str> {
        self.0
            .iter()
            .rev()
            .find(|(p, u)| !p.is_empty() && *u == uri && self.uri(p) == Some(uri))
            .map(|(p, _)| *p)
    }

    pub(crate) fn matches(&self, key: &str, uri: &str, local: &str) -> bool {
        key.split_once(':')
            .is_some_and(|(p, n)| n == local && p != "xmlns" && self.uri(p) == Some(uri))
    }

    pub(crate) fn attribute<'t>(
        &self,
        raw: &'t str,
        uri: &str,
        local: &str,
    ) -> Option<(&'t str, &'t str)> {
        raw_attributes(&raw.as_bytes()[1..]).find_map(|(key, v)| {
            let name = std::str::from_utf8(key).ok()?;
            self.matches(name, uri, local)
                .then(|| (name, std::str::from_utf8(v).unwrap()))
        })
    }

    pub(crate) fn available(&self, preferred: &str, uri: &str) -> String {
        let mut prefix = preferred.to_owned();
        let mut i = 0;
        while self.uri(&prefix).is_some_and(|bound| bound != uri) {
            i += 1;
            prefix = format!("{preferred}{i}");
        }
        prefix
    }

    pub(crate) fn set(
        &self,
        tag: &mut String,
        uri: &str,
        preferred: &str,
        local: &str,
        value: Option<&str>,
    ) {
        let base = tag.as_ptr() as usize;
        if let Some((key, old)) = self.attribute(tag, uri, local) {
            let start = old.as_ptr() as usize - base;
            let end = start + old.len();
            if let Some(value) = value {
                if unescape(old.as_bytes()) != value {
                    let mut escaped = escape_attribute(value);
                    if tag.as_bytes()[start - 1] == b'\'' {
                        escaped = escaped.replace('\'', "&apos;");
                    }
                    tag.replace_range(start..end, &escaped);
                }
            } else {
                let from = key.as_ptr() as usize - base;
                tag.replace_range(tag[..from].trim_end().len()..end + 1, "");
            }
        } else if let Some(value) = value {
            let prefix = self
                .prefix_for(uri)
                .map(str::to_owned)
                .unwrap_or_else(|| self.available(preferred, uri));
            let mut add = String::new();
            if self.uri(&prefix) != Some(uri) {
                add.push_str(&format!(r#" xmlns:{prefix}="{uri}""#));
            }
            add.push_str(&format!(
                r#" {prefix}:{local}="{}""#,
                escape_attribute(value)
            ));
            let end = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
            tag.insert_str(end, &add);
        }
    }
}

/// Advance once in document order, retaining only declarations in scope.
pub(crate) struct Cursor<'a> {
    xml: &'a str,
    reader: Reader<&'a [u8]>,
    base: usize,
    marks: Vec<usize>,
    bindings: Bindings<'a>,
}

impl<'a> Cursor<'a> {
    pub(crate) fn new(xml: &'a str) -> Self {
        let original_len = xml.len();
        let xml = xml.strip_prefix('\u{feff}').unwrap_or(xml);
        Self {
            xml,
            reader: Reader::from_str(xml),
            base: original_len - xml.len(),
            marks: Vec::new(),
            bindings: Bindings::default(),
        }
    }

    pub(crate) fn before(&mut self, offset: usize) -> litchi_core::Result<Bindings<'a>> {
        while self.base + (self.reader.buffer_position() as usize) < offset {
            let start = self.reader.buffer_position() as usize;
            match self
                .reader
                .read_event()
                .map_err(|e| litchi_core::Error::InvalidFormat(e.to_string()))?
            {
                Event::Start(_) => self.marks.push(
                    self.bindings
                        .enter(&self.xml[start..self.reader.buffer_position() as usize]),
                ),
                Event::End(_) => self.bindings.0.truncate(self.marks.pop().unwrap_or(0)),
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(Bindings(self.bindings.0.clone()))
    }
}
