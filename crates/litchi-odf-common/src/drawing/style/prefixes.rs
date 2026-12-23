//! Alternate namespace spellings in style definitions. The projected tags
//! are only for reading. All splice offsets still refer to the source XML.

use crate::{
    core::private::BindingTracker,
    namespace::{DRAWNS, FONS, PRESENTATIONNS, STYLENS},
};
use litchi_core::{
    Error, Result,
    edit::{Refusal, RefusalKind},
};
use quick_xml::{
    Reader,
    events::Event,
    name::{QName, ResolveResult},
};

static URIS: [&str; 4] = [STYLENS, DRAWNS, FONS, PRESENTATIONNS];

/// Only tags whose qualified names differ from the writer's spelling.
#[derive(Default, Debug, Clone)]
pub struct StyleTags(Vec<(usize, String)>);

impl StyleTags {
    /// Resolve alternate prefixes through the end of the style collection.
    /// The preferred spellings are style, drawing, FO and presentation.
    pub fn read(xml: &str, names: [&str; 4]) -> Self {
        let mut result = Self::default();
        let Ok(mut bindings) = BindingTracker::new() else {
            return result;
        };
        let mut reader = Reader::from_str(xml);
        let bom = xml.len() - xml.trim_start_matches('\u{feff}').len();
        let mut root = true;
        loop {
            let at = bom + reader.buffer_position() as usize;
            let Ok(event) = reader.read_event() else {
                break;
            };
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if root {
                        root = false;
                        // Usually the root binds every namespace exactly once.
                        if !tag.attributes().with_checks(false).flatten().any(|attr| {
                            attr.key
                                .as_ref()
                                .strip_prefix(b"xmlns:")
                                .is_some_and(|key| {
                                    attr.value.contains(&b'&')
                                        || URIS.iter().zip(names).any(|(uri, name)| {
                                            (attr.value.as_ref() == uri.as_bytes())
                                                != (key == name.as_bytes())
                                        })
                                })
                        }) && memchr::memmem::find(reader.get_ref(), b"xmlns:").is_none()
                        {
                            break;
                        }
                    }
                    if bindings.push(&tag).is_err() {
                        break;
                    }
                    if tag.local_name().as_ref() == b"body"
                        && matches!(
                            bindings.resolve_element(tag.name()),
                            Ok((ResolveResult::Bound(uri),_)) if uri.as_ref()==crate::namespace::OFFICENS.as_bytes()
                        )
                    {
                        break;
                    } else if matches!(tag.local_name().as_ref(), b"style" | b"default-style")
                        || tag.local_name().as_ref().ends_with(b"-properties")
                    {
                        let end = bom + reader.buffer_position() as usize;
                        if let Some(raw) = xml.get(at..end)
                            && let Some(tag) = project(raw, &bindings, names)
                        {
                            result.0.push((at, tag));
                        }
                    }
                    if empty {
                        bindings.pop();
                    }
                },
                Event::End(_) => bindings.pop(),
                Event::Eof => break,
                _ => {},
            }
        }
        result
    }

    /// Projected start tag at a source offset, when one was needed.
    pub fn get(&self, start: usize) -> Option<&str> {
        let index = self.0.binary_search_by_key(&start, |(at, _)| *at).ok()?;
        Some(&self.0[index].1)
    }

    /// Only a definition being rewritten or copied needs consistent prefixes.
    pub fn check(&self, start: usize, end: usize) -> Result<()> {
        let i = self.0.partition_point(|(at, _)| *at < start);
        if self.0.get(i).is_some_and(|(at, _)| *at < end) {
            return Err(unsupported_prefix());
        }
        Ok(())
    }
}

/// Refusal for a style that cannot be spliced safely by qualified name.
pub fn unsupported_prefix() -> Error {
    Error::Refused(Refusal::new(
        RefusalKind::UnsupportedOperation,
        "odf.style",
        "this style uses alternate or shadowed namespace prefixes",
    ))
}

fn project(raw: &str, bindings: &BindingTracker, names: [&str; 4]) -> Option<String> {
    let tag = super::StartTag::parse(raw).ok()?;
    let mut out = String::new();
    let mut cursor = 0;
    for key in std::iter::once(tag.name).chain(tag.attributes.iter().map(|a| a.key)) {
        let Some((prefix, _)) = key.split_once(':') else {
            continue;
        };
        if prefix == "xmlns" {
            continue;
        }
        let Ok(ResolveResult::Bound(uri)) = bindings.resolve_prefix(QName(key.as_bytes()).prefix())
        else {
            continue;
        };
        let name = match URIS.iter().position(|u| u.as_bytes() == uri.as_ref()) {
            Some(i) => names[i],
            None if names.contains(&prefix) => "",
            None => continue,
        };
        if name != prefix {
            // The name can be a long producer-supplied prefix. Avoid
            // multiplying a large root declaration by the attribute count.
            if name.len() > 256 {
                return Some(raw.to_owned());
            }
            // Keys borrow from raw. Keep the attribute values and quoting intact.
            let at = key.as_ptr() as usize - raw.as_ptr() as usize;
            out.push_str(&raw[cursor..at]);
            out.push_str(name);
            cursor = at + prefix.len();
        }
    }
    if cursor == 0 {
        // Adding a new attribute must not pick up a different URI from
        // a nearer declaration of the writer's usual prefix.
        let shadowed = URIS.iter().zip(names).any(|(uri, name)| {
            matches!(bindings.resolve_prefix(QName(format!("{name}:").as_bytes()).prefix()),
                Ok(ResolveResult::Bound(bound)) if bound.as_ref()!=uri.as_bytes())
        });
        return shadowed.then(|| raw.to_owned());
    }
    out.push_str(&raw[cursor..]);
    Some(out)
}
