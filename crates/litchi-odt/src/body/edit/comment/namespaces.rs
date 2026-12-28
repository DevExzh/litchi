//! Extended comment and break operations use the part's root spellings.
use super::{Body, Ns, Result, invalid, xml};
use quick_xml::{
    Decoder,
    events::Event,
    name::{Namespace, ResolveResult},
};
use std::borrow::Cow;

// The namespace resolver supplies lexical attribute values. Use the same
// XML normalization for declarations and for resolved names.
pub(super) fn uri(ns: ResolveResult<'_>, decoder: Decoder) -> Result<Option<Cow<'_, str>>> {
    litchi_odf_common::namespace::resolved_namespace_uri(&ns, decoder, "ODT comment")
}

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

// A marker can move between paragraphs. Only prefixes used by the
// writer or by names in the moved fragment need a stable meaning.
// A default namespace applies to elements, never to attributes.
#[derive(Default)]
struct Binding<'a> {
    global: Option<Cow<'a, str>>,
    local: bool,
    used: bool,
}

fn rebound(xml: &str, prefixes: &xml::Prefixes) -> bool {
    let mut reader = quick_xml::NsReader::from_str(xml);
    let mut bindings = std::collections::HashMap::<&str, Binding<'_>>::new();
    let mut marker = None;
    loop {
        let event = reader.read_event();
        let tag = match &event {
            Ok(Event::Start(t) | Event::Empty(t)) => t,
            Ok(Event::End(_)) => {
                if marker == Some(reader.resolver().level()) {
                    marker = None;
                }
                continue;
            },
            Ok(Event::Eof) => return false,
            Err(_) => return true,
            _ => continue,
        };
        let scope = reader.resolver();
        let level = scope.level();
        let (ns, local) = scope.resolve_element(tag.name());
        // A missing binding has no declaration value to decode.
        let office = if matches!(ns, ResolveResult::Bound(_))
            && matches!(local.as_ref(), b"text" | b"annotation" | b"annotation-end")
        {
            let Ok(resolved) = uri(ns, reader.decoder()) else {
                return true;
            };
            resolved.as_deref() == Some(Ns::Office.uri())
        } else {
            false
        };
        let body = office && local.as_ref() == b"text";
        let endpoint = office && matches!(local.as_ref(), b"annotation" | b"annotation-end");
        if endpoint && marker.is_none() && matches!(event, Ok(Event::Start(_))) {
            marker = Some(level);
        }
        let fragment = endpoint || marker.is_some();
        let declarations = memchr::memmem::find(tag, b"xmlns").is_some();
        if !fragment && !declarations {
            continue;
        }
        let start = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        let Some(end) = xml::tag_end(xml.as_bytes(), start) else {
            return true;
        };
        let raw = &xml[start..end];
        if declarations {
            let root_only =
                level == 1 && memchr::memmem::find(&xml.as_bytes()[end..], b"xmlns").is_none();
            for (key, value) in xml::attributes(raw) {
                let Some(prefix) = xml::declaration(key) else {
                    continue;
                };
                let ns = ResolveResult::Bound(Namespace(value.as_bytes()));
                let Ok(Some(uri)) = uri(ns, reader.decoder()) else {
                    return true;
                };
                if occupied(prefixes, prefix, &uri) {
                    return true;
                }
                if root_only {
                    continue;
                }
                let binding = bindings.entry(prefix).or_default();
                if binding.global.as_deref() == Some(&*uri) {
                    continue;
                }
                if level == 1 || body {
                    binding.global = Some(uri);
                } else if endpoint || changed(prefixes, prefix, &uri) {
                    return true;
                } else if !fragment {
                    binding.local = true;
                    if binding.used {
                        return true;
                    }
                }
            }
            if root_only {
                return false;
            }
        }
        if fragment {
            let element = xml::tag_name(raw).split_once(':').map_or("", |pair| pair.0);
            let attrs = xml::attributes(raw)
                .filter_map(|(key, _)| key.split_once(':').map(|q| q.0))
                .filter(|&p| p != "xmlns");
            for prefix in std::iter::once(element).chain(attrs) {
                let binding = bindings.entry(prefix).or_default();
                if binding.local {
                    return true;
                }
                binding.used = true;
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
