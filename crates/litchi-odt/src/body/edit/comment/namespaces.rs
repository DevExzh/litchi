//! Extended comment and break operations use the part's root spellings.
use super::{Body, Ns, Result, invalid, xml};
use quick_xml::events::Event;

impl Body<'_> {
    /// Whether a local declaration changes the meaning of a root prefix
    /// or introduces a different spelling for a comment or break namespace.
    #[must_use]
    pub fn has_rebound_prefixes(self) -> bool {
        *self.tree().rebound_prefixes.get_or_init(|| {
            rebound(self.content(), self.prefixes())
                || rebound(self.styles, &self.tree().style_prefixes)
        })
    }
}

pub(super) fn check(body: Body<'_>) -> Result<()> {
    if body.has_rebound_prefixes() {
        return Err(invalid(
            "this ODT document gives namespace prefixes a second meaning",
        ));
    }
    Ok(())
}

fn rebound(xml: &str, prefixes: &xml::Prefixes) -> bool {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut root = None;
    while let Ok(event) = reader.read_event() {
        let tag = match event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::Eof => break,
            _ => continue,
        };
        let start = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        let Some(end) = xml::tag_end(xml.as_bytes(), start) else {
            return true;
        };
        if root.is_none() {
            // Normal documents have no more namespace declarations.
            if memchr::memmem::find(&xml.as_bytes()[end..], b"xmlns").is_none() {
                break;
            }
            root = Some(
                xml::attributes(&xml[start..end])
                    .filter_map(|(key, uri)| Some((xml::declaration(key)?, xml::unescape(uri))))
                    .collect::<std::collections::HashMap<_, _>>(),
            );
            continue;
        }
        let raw = &xml[start..end];
        if !raw.contains("xmlns") {
            continue;
        }
        for (key, value) in xml::attributes(raw) {
            let Some(prefix) = xml::declaration(key) else {
                continue;
            };
            let uri = xml::unescape(value);
            if let Some(original) = root.as_ref().and_then(|r| r.get(prefix)) {
                if *original != uri {
                    return true;
                }
                continue;
            }
            // For undeclared names the body reader and writer use the
            // conventional prefix, including on newly generated comments.
            if [
                Ns::Office,
                Ns::Text,
                Ns::Dc,
                Ns::Meta,
                Ns::Loext,
                Ns::Style,
                Ns::Fo,
            ]
            .into_iter()
            .any(|ns| (prefixes.prefix(ns) == prefix) != (ns.uri() == uri))
            {
                return true;
            }
        }
    }
    false
}
