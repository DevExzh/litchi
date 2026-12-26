//! XLink bindings for href reads and writes. Text-only reads never need them.

use super::{Kind, Node, Ns, xml};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::borrow::Cow;
use std::ops::Range;

#[derive(Debug)]
struct Scope {
    start: u32,
    end: u32,
    prefix: Range<u32>,
    bound: bool,
    parent: Option<usize>,
}

/// The common root-only case needs no per-link storage. Keep only declarations
/// of XLink and declarations that shadow a previous XLink prefix.
#[derive(Debug, Default)]
pub(super) struct Bindings(Vec<Scope>);

impl Bindings {
    pub(super) fn read(xml: &str, namespace: Ns) -> Self {
        let mut reader = Reader::from_str(xml);
        let offsets = crate::core::private::XmlOffsets::new(xml);
        let mut scopes = Vec::<Scope>::new();
        let mut stack = Vec::new();
        let mut active = None;
        while let Ok(event) = reader.read_event() {
            let Ok(end) = offsets.position_u32(reader.buffer_position()) else {
                break;
            };
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let empty = matches!(event, Event::Empty(_));
                    let start = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
                    let previous = active;
                    let raw = &xml[start..end as usize];
                    if raw.contains("xmlns:") {
                        for (key, value) in xml::attributes(raw) {
                            let Some(prefix) = key.strip_prefix("xmlns:") else {
                                continue;
                            };
                            let bound = xml::unescape(value) == namespace.uri();
                            if !bound && !visible(xml, &scopes, active, prefix) {
                                continue;
                            }
                            let offset = (prefix.as_ptr() as usize - xml.as_ptr() as usize) as u32;
                            scopes.push(Scope {
                                start: start as u32,
                                end: if empty { end } else { u32::MAX },
                                prefix: offset..offset + prefix.len() as u32,
                                bound,
                                parent: active,
                            });
                            active = Some(scopes.len() - 1);
                        }
                    }
                    if stack.is_empty()
                        && memchr::memmem::find(&xml.as_bytes()[end as usize..], b"xmlns:")
                            .is_none()
                    {
                        break;
                    }
                    if empty {
                        active = previous;
                    } else {
                        stack.push(previous);
                    }
                },
                Event::End(_) => {
                    let parent = stack.pop().flatten();
                    while active != parent
                        && let Some(i) = active
                    {
                        scopes[i].end = end;
                        active = scopes[i].parent;
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Self(scopes)
    }

    pub(super) fn bound(&self, xml: &str, start: u32, prefix: &str) -> bool {
        visible(xml, &self.0, self.at(start), prefix)
    }

    fn at(&self, start: u32) -> Option<usize> {
        let mut i = self
            .0
            .partition_point(|s| s.start <= start)
            .checked_sub(1)?;
        while self.0[i].end <= start {
            i = self.0[i].parent?;
        }
        Some(i)
    }
}

fn visible(xml: &str, scopes: &[Scope], mut index: Option<usize>, prefix: &str) -> bool {
    while let Some(i) = index {
        let s = &scopes[i];
        if &xml[s.prefix.start as usize..s.prefix.end as usize] == prefix {
            return s.bound;
        }
        index = s.parent;
    }
    false
}

impl<'a> Node<'a> {
    fn link_scope(self) -> (&'a [Scope], Option<usize>) {
        let bindings = self
            .body
            .tree
            .links
            .get_or_init(|| Bindings::read(self.body.content, Ns::Xlink));
        (&bindings.0, bindings.at(self.body.data(self.id).start))
    }

    pub(super) fn href(self) -> Option<(&'a str, &'a str)> {
        let (scopes, active) = self.link_scope();
        xml::attributes(self.start_tag()).find_map(|(k, v)| {
            let name = k.strip_suffix(":href")?;
            visible(self.body.content, scopes, active, name).then_some((name, v))
        })
    }

    /// The bookmark or other place in this document a hyperlink refers to:
    /// its target without the leading `#`.
    #[must_use]
    pub fn link_anchor(self) -> Option<Cow<'a, str>> {
        memchr::memchr(b'#', self.start_tag().as_bytes())?;
        match xml::unescape(self.href()?.1) {
            Cow::Borrowed(href) => href.strip_prefix('#').map(Cow::Borrowed),
            Cow::Owned(href) => href
                .strip_prefix('#')
                .map(|name| Cow::Owned(name.to_owned())),
        }
    }

    /// The actual XLink prefix for this hyperlink, or an in-scope prefix
    /// for adding a missing URL. Foreign attributes named href are ignored.
    #[must_use]
    pub(super) fn href_prefix(self) -> Option<&'a str> {
        if self.kind() != Kind::Hyperlink {
            return None;
        }
        if let Some((name, _)) = self.href() {
            return Some(name);
        }
        let (scopes, active) = self.link_scope();
        let mut index = active;
        while let Some(i) = index {
            let s = &scopes[i];
            let name = &self.body.content[s.prefix.start as usize..s.prefix.end as usize];
            if s.bound && visible(self.body.content, scopes, active, name) {
                return Some(name);
            }
            index = s.parent;
        }
        None
    }
}

/// Validate an ODT hyperlink target for insertion or replacement.
///
/// # Errors
/// Returns an error for an empty or oversized URL, invalid XML text or
/// a script target.
pub fn check_href(value: &str) -> litchi_core::Result<()> {
    if value.is_empty() || value.len() > 8192 {
        return Err(litchi_core::Error::InvalidFormat(
            "ODT hyperlink targets hold 1 to 8192 bytes".into(),
        ));
    }
    xml::check_text(value, "hyperlink target")?;
    let scheme = value.split(':').next().unwrap_or_default();
    if value.contains(':') && scheme.eq_ignore_ascii_case("javascript") {
        return Err(litchi_core::Error::InvalidFormat(
            "ODT hyperlinks stay inert: script targets are refused".into(),
        ));
    }

    Ok(())
}
