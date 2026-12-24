//! Alternate namespace spellings in style definitions. The projected tags
//! use the writer’s preferred attribute names. Offsets refer to the input.

use crate::{
    core::private::BindingTracker,
    namespace::{DRAWNS, FONS, PRESENTATIONNS, STYLENS},
};
use litchi_core::{
    Error, Result,
    edit::{Refusal, RefusalKind},
};
use quick_xml::{Reader, events::Event};

static URIS: [&str; 4] = [STYLENS, DRAWNS, FONS, PRESENTATIONNS];

/// Only tags whose qualified names differ from the writer's spelling.
#[derive(Default, Debug, Clone, PartialEq, Eq)]
pub struct StyleTags(Vec<(usize, String, bool)>);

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
                    if bindings.push(&tag).is_err() {
                        break;
                    }
                    if root {
                        root = false;
                        // Usually the root binds each style namespace once.
                        if !bindings.named_bindings().any(|(key, value)| {
                            URIS.iter().zip(names).any(|(uri, name)| {
                                (value == uri.as_bytes()) != (key == name.as_bytes())
                            })
                        }) && !xml[xml.len() - reader.get_ref().len()..].contains("xmlns:")
                        {
                            break;
                        }
                    } else if tag.local_name().as_ref() == b"body"
                        && namespace(
                            &bindings,
                            tag.name().prefix().map_or(&[], |p| p.into_inner()),
                        ) == Some(crate::namespace::OFFICENS.as_bytes())
                    {
                        break;
                    } else if matches!(
                        tag.local_name().as_ref(),
                        b"style" | b"default-style" | b"tab-stop"
                    ) || tag.local_name().as_ref().ends_with(b"-properties")
                    {
                        let end = bom + reader.buffer_position() as usize;
                        if let Some(raw) = xml.get(at..end)
                            && let Some((projected, safe)) = project(raw, &bindings, names)
                        {
                            // Tab stops use the projection only for reading.
                            // Writers copy the original or replace the whole list.
                            let safe = safe || tag.local_name().as_ref() == b"tab-stop";
                            result.0.push((at, projected, safe));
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
        let index = self.0.binary_search_by_key(&start, |(at, ..)| *at).ok()?;
        Some(&self.0[index].1)
    }

    /// Only a definition being rewritten or copied needs consistent prefixes.
    pub fn check(&self, start: usize, end: usize) -> Result<()> {
        let i = self.0.partition_point(|(at, ..)| *at < start);
        if self.0[i..]
            .iter()
            .take_while(|(at, ..)| *at < end)
            .any(|(_, _, safe)| !*safe)
        {
            return Err(unsupported_prefix());
        }
        Ok(())
    }
}

/// Refusal for a style that cannot be spliced safely by qualified name.
fn unsupported_prefix() -> Error {
    Error::Refused(Refusal::new(
        RefusalKind::UnsupportedOperation,
        "odf.style",
        "this style uses alternate or shadowed namespace prefixes",
    ))
}

#[inline(never)]
fn namespace<'a>(bindings: &'a BindingTracker, prefix: &[u8]) -> Option<&'a [u8]> {
    bindings
        .named_bindings()
        .find(|(name, _)| *name == prefix)
        .map(|(_, uri)| uri)
}

fn project(raw: &str, bindings: &BindingTracker, names: [&str; 4]) -> Option<(String, bool)> {
    let tag = super::StartTag::parse(raw).ok()?;
    let mut out = String::new();
    // Copied start tags retain their original end tags. Changing the
    // element prefix, or using a shadowed writer prefix, is unsafe.
    let mut safe = URIS.iter().zip(names).all(|(uri, name)| {
        namespace(bindings, name.as_bytes()).is_none_or(|bound| bound == uri.as_bytes())
    });
    let mut cursor = 0;
    for key in std::iter::once(tag.name).chain(tag.attributes.iter().map(|a| a.key)) {
        let Some((prefix, _)) = key.split_once(':') else {
            continue;
        };
        if prefix == "xmlns" {
            continue;
        }
        let Some(uri) = namespace(bindings, prefix.as_bytes()) else {
            continue;
        };
        let name = match URIS.iter().position(|u| u.as_bytes() == uri) {
            Some(i) => names[i],
            None if names.contains(&prefix) => "",
            None => continue,
        };
        if name != prefix {
            safe &= key.as_ptr() != tag.name.as_ptr()
                && namespace(bindings, name.as_bytes()) == Some(uri);
            // The name can be a long producer-supplied prefix. Avoid
            // multiplying a large root declaration by the attribute count.
            if name.len() > 256 {
                return Some((raw.to_owned(), false));
            }
            // Keys borrow from raw. Keep the attribute values and quoting intact.
            let at = key.as_ptr() as usize - raw.as_ptr() as usize;
            out.push_str(&raw[cursor..at]);
            out.push_str(name);
            cursor = at + prefix.len();
        }
    }
    if cursor == 0 {
        return (!safe).then(|| (raw.to_owned(), false));
    }
    out.push_str(&raw[cursor..]);
    Some((out, safe))
}
