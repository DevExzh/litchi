//! Extended comment and break operations use the part's root spellings.
use super::{Body, Ns, Result, invalid, xml};
use quick_xml::events::Event;

impl Body<'_> {
    /// Whether extended comment or break edits could change namespace bindings.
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

// A local declaration can stay with its own element. It cannot supply
// names to a marker that may be moved out of that element.
fn rebound(xml: &str, prefixes: &xml::Prefixes) -> bool {
    let mut reader = quick_xml::Reader::from_str(xml);
    #[derive(Clone, Copy)]
    enum Site {
        Root,
        Body,
        Fragment,
        Local,
    }
    let mut bindings = std::collections::HashMap::new();
    let mut depth = 0usize;
    let mut marker = None;
    loop {
        let event = reader.read_event();
        let tag = match &event {
            Ok(Event::Start(t) | Event::Empty(t)) => t,
            Ok(Event::End(_)) => {
                depth -= 1;
                if marker == Some(depth) {
                    marker = None;
                }
                continue;
            },
            Ok(Event::Eof) => return false,
            Err(_) => return true,
            _ => continue,
        };
        let level = depth;
        depth += usize::from(matches!(event, Ok(Event::Start(_))));
        let start = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        let Some(end) = xml::tag_end(xml.as_bytes(), start) else {
            return true;
        };
        let raw = &xml[start..end];
        let only_root =
            level == 0 && memchr::memmem::find(&xml.as_bytes()[end..], b"xmlns").is_none();
        let name = xml::tag_name(raw);
        let local = xml::tag_name_local(name.as_bytes());
        let endpoint = matches!(local, b"annotation" | b"annotation-end");
        if endpoint && marker.is_none() && level < depth {
            marker = Some(level);
        }
        if raw.contains("xmlns") {
            let layout = matches!(local, b"style" | b"paragraph-properties")
                || xml::attributes(raw).any(|(key, _)| {
                    matches!(
                        xml::tag_name_local(key.as_bytes()),
                        b"style-name"
                            | b"break-before"
                            | b"break-after"
                            | b"master-page-name"
                            | b"page-number"
                    )
                });
            for (key, value) in xml::attributes(raw) {
                let Some(prefix) = xml::declaration(key) else {
                    continue;
                };
                let uri = xml::unescape(value);
                if occupied(prefixes, prefix, &uri) {
                    return true;
                }
                if only_root {
                    continue;
                }
                if let Some((original, site)) = bindings.get(prefix) {
                    if *original != uri {
                        return true;
                    }
                    if matches!(site, Site::Root) {
                        continue;
                    }
                    if matches!(site, Site::Local) && marker.is_some() {
                        return true;
                    }
                }
                let site = if level == 0 {
                    Site::Root
                } else if endpoint || layout || changed(prefixes, prefix, &uri) {
                    return true;
                } else if prefixes.is(name.as_bytes(), Ns::Office, "text") {
                    Site::Body
                } else if marker.is_some() {
                    Site::Fragment
                } else {
                    Site::Local
                };
                bindings.insert(prefix, (uri, site));
            }
        }
        if only_root {
            return false;
        }
        if endpoint || marker.is_some() {
            let inherited = |prefix: &str| matches!(bindings.get(prefix), Some((_, Site::Local)));
            let uses_local = |key: &str| key.split_once(':').is_some_and(|(p, _)| inherited(p));
            if uses_local(name)
                || !name.contains(':') && inherited("")
                || xml::attributes(raw).any(|(key, _)| uses_local(key))
            {
                return true;
            }
        }
    }
}

// A prefix absent from the writer's table may already belong to a
// producer. A declaration on office:text would shadow the whole body.
fn occupied(prefixes: &xml::Prefixes, prefix: &str, uri: &str) -> bool {
    if prefix == "officeooo" && uri != litchi_odf_common::namespace::OFFICEOOONS {
        return true;
    }
    WRITTEN.iter().any(|&ns| {
        (prefix == ns.conventional() || prefix == prefixes.prefix(ns)) && uri != ns.uri()
    })
}

static WRITTEN: &[Ns] = &[
    Ns::Office,
    Ns::Text,
    Ns::Dc,
    Ns::Meta,
    Ns::Loext,
    Ns::Style,
    Ns::Fo,
];

fn changed(prefixes: &xml::Prefixes, prefix: &str, uri: &str) -> bool {
    WRITTEN
        .iter()
        .any(|&ns| ns.uri() == uri && prefixes.prefix(ns) != prefix)
}
