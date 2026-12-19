//! Text effects a note run inherits from the styles part. A Word 2010 text
//! fill or outline in the document defaults, in the run's character style or
//! in its paragraph's style, each through `w:basedOn`, paints the run's
//! glyphs over `w:color` just as one in the run's own properties does.

use super::runs::{Run, WORD_2010};
use crate::namespace::is_wordprocessing_namespace;
use crate::styles::Type;
use crate::styles::catalog::{Catalog, Entry};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, PrefixDeclaration, ResolveResult};
use quick_xml::reader::NsReader;

/// The deepest element nesting the effect scan follows.
const MAX_DEPTH: usize = 256;

/// The text effects of a styles part, for the runs of one note.
pub(super) struct Inherited {
    /// The document-default run properties paint the glyphs.
    defaults: bool,
    catalog: Option<Catalog>,
}

impl Inherited {
    /// Read the styles part `xml`. A part the readers cannot read leaves the
    /// note's own markup to decide, as without a styles part.
    pub(super) fn new(xml: Option<std::sync::Arc<Vec<u8>>>) -> Self {
        let Some(xml) = xml else {
            return Self {
                defaults: false,
                catalog: None,
            };
        };
        Self {
            defaults: paints(
                &xml,
                &[],
                &[b"styles", b"docDefaults", b"rPrDefault", b"rPr"],
            ),
            catalog: Catalog::from_xml(xml).ok(),
        }
    }

    /// Whether `run`, in a paragraph whose `w:pStyle` elements name
    /// `paragraph`, inherits a text fill or outline. A run naming no
    /// character style, or only missing ones, takes the default character
    /// style, and a paragraph likewise the default paragraph style.
    pub(super) fn paints(&self, run: &Run, paragraph: &[String]) -> bool {
        if self.defaults {
            return true;
        }
        let Some(catalog) = &self.catalog else {
            return false;
        };
        [
            (&run.styles[..], Type::Character),
            (paragraph, Type::Paragraph),
        ]
        .into_iter()
        .any(|(names, kind)| {
            let mut named = names.iter().filter_map(|name| catalog.get(name)).peekable();
            if named.peek().is_some() {
                named.any(|entry| chain_paints(catalog, entry))
            } else {
                catalog
                    .entries()
                    .iter()
                    .find(|entry| entry.is_default() && entry.kind() == Some(kind))
                    .is_some_and(|entry| chain_paints(catalog, entry))
            }
        })
    }
}

/// Whether `entry` or a style it is based on paints the glyphs. A
/// `w:basedOn` cycle ends the walk at the first style seen twice.
fn chain_paints(catalog: &Catalog, entry: &Entry) -> bool {
    let mut seen: Vec<&str> = Vec::new();
    let mut current = Some(entry);
    while let Some(entry) = current {
        if seen.contains(&entry.id()) {
            return false;
        }
        seen.push(entry.id());
        if catalog
            .run_properties_xml(entry)
            .is_some_and(|(xml, bindings)| paints(&xml, &bindings, &[b"r", b"rPr"]))
        {
            return true;
        }
        current = entry.based_on().and_then(|parent| catalog.get(parent));
    }
    false
}

/// Whether the run properties reached through the WordprocessingML elements
/// `path` from the root of `xml`, read with `inherited` in scope, hold a
/// Word 2010 `textFill` or `textOutline` as a property extension: a child
/// in another namespace, or nested only in such children. A change
/// snapshot's properties are not the run's. XML the scan cannot read holds
/// none.
fn paints(xml: &[u8], inherited: &[(Option<Vec<u8>>, Vec<u8>)], path: &[&[u8]]) -> bool {
    let mut reader = NsReader::from_reader(xml);
    for (prefix, namespace) in inherited {
        let prefix = prefix
            .as_deref()
            .map_or(PrefixDeclaration::Default, PrefixDeclaration::Named);
        if reader
            .resolver_mut()
            .add(prefix, Namespace(namespace))
            .is_err()
        {
            return false;
        }
    }
    // Per open element: whether it lies on `path` (`Path`), is the run
    // properties or an extension inside them (`Region`), or neither.
    #[derive(Clone, Copy, PartialEq, Eq)]
    enum Open {
        Path,
        Region,
        Other,
    }
    let mut open: Vec<Open> = Vec::new();
    loop {
        let Ok(event) = reader.read_event() else {
            return false;
        };
        let (tag, empty) = match &event {
            Event::Start(tag) => (tag, false),
            Event::Empty(tag) => (tag, true),
            Event::End(_) => {
                open.pop();
                continue;
            },
            Event::Eof => return false,
            _ => continue,
        };
        if open.len() >= MAX_DEPTH {
            return false;
        }
        let resolved = reader.resolver().resolve_element(tag.name()).0;
        let local = tag.local_name();
        let local = local.as_ref();
        let parent = open.last().copied();
        let on_path = parent.is_none_or(|parent| parent == Open::Path);
        let state = if on_path
            && open.len() < path.len()
            && is_wordprocessing_namespace(&resolved)
            && local == path[open.len()]
        {
            if open.len() + 1 == path.len() {
                Open::Region
            } else {
                Open::Path
            }
        } else if parent == Some(Open::Region)
            && matches!(resolved, ResolveResult::Bound(_))
            && !is_wordprocessing_namespace(&resolved)
        {
            if matches!(
                resolved,
                ResolveResult::Bound(namespace) if namespace.as_ref() == WORD_2010
            ) && matches!(local, b"textFill" | b"textOutline")
            {
                return true;
            }
            Open::Region
        } else {
            Open::Other
        };
        if !empty {
            open.push(state);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

    fn defaults(styles: &str) -> bool {
        Inherited::new(Some(std::sync::Arc::new(styles.as_bytes().to_vec()))).defaults
    }

    #[test]
    fn document_defaults_paint_only_through_their_run_properties() {
        let fill = format!(r#"<x:textFill xmlns:x="{W14}"><x:noFill/></x:textFill>"#);
        let wrap = |inner: &str| format!(r#"<w:styles xmlns:w="{W}">{inner}</w:styles>"#);
        assert!(defaults(&wrap(&format!(
            "<w:docDefaults><w:rPrDefault><w:rPr>{fill}</w:rPr></w:rPrDefault></w:docDefaults>"
        ))));
        // Paragraph defaults, a change snapshot and a stray prefix do not.
        for inner in [
            format!("<w:docDefaults><w:pPrDefault><w:pPr><w:rPr>{fill}</w:rPr></w:pPr></w:pPrDefault></w:docDefaults>"),
            format!("<w:docDefaults><w:rPrDefault><w:rPr><w:rPrChange><w:rPr>{fill}</w:rPr></w:rPrChange></w:rPr></w:rPrDefault></w:docDefaults>"),
            "<w:docDefaults><w:rPrDefault><w:rPr><w14:textFill xmlns:w14=\"urn:other\"/></w:rPr></w:rPrDefault></w:docDefaults>".to_owned(),
            format!("<w:docDefaults/><w:latentStyles>{fill}</w:latentStyles>"),
        ] {
            assert!(!defaults(&wrap(&inner)), "{inner}");
        }
        assert!(!defaults("<not-xml"));
    }
}
