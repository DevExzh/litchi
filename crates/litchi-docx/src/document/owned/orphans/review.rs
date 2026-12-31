//! Reconcile objects after accepting a deletion or rejecting an insertion.
//! References inside pending revisions still count as uses.

use super::super::{NoteKind, stories};
use super::{Edit, Package, Result, xml_error};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{
    XmlVersion,
    events::Event,
    name::{Namespace, ResolveResult},
    reader::NsReader,
};
use std::collections::{BTreeSet, HashSet};

#[derive(Default)]
struct References {
    links: BTreeSet<String>,
    footnotes: HashSet<u32>,
    endnotes: HashSet<u32>,
}

fn references(xml: &[u8], strict: bool, protect: Option<&BTreeSet<String>>) -> Result<References> {
    let word = ResolveResult::Bound(Namespace(stories::word_namespace(strict).as_bytes()));
    let rels = ResolveResult::Bound(Namespace(
        stories::relationships_namespace(strict).as_bytes(),
    ));
    let mut reader = NsReader::from_reader(xml);
    let mut refs = References::default();
    loop {
        let tag = match reader.read_event().map_err(|_| xml_error())? {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::Eof => return Ok(refs),
            _ => continue,
        };
        let (ns, local) = reader.resolver().resolve_element(tag.name());
        for attr in tag.unchecked_attributes() {
            let attr = attr.map_err(|_| xml_error())?;
            let (namespace, name) = reader.resolver().resolve_attribute(attr.key);
            let value = || {
                attr.decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                    .map_err(|_| xml_error())
            };
            // As in the owning editor, a surviving attribute naming a
            // relationship also protects it in legacy or extension markup.
            if namespace == rels {
                refs.links.insert(value()?.into_owned());
            } else if let Some(id) =
                protect.and_then(|ids| super::named(&attr, ids, reader.decoder()))
            {
                refs.links.insert(id);
            } else if ns == word && namespace == word && name.as_ref() == b"id" {
                let notes = match local.as_ref() {
                    b"footnoteReference" => &mut refs.footnotes,
                    b"endnoteReference" => &mut refs.endnotes,
                    _ => continue,
                };
                if let Ok(id) = value()?.trim().parse() {
                    notes.insert(id);
                }
            }
        }
    }
}

impl Edit<Package> {
    pub(crate) fn review_cleanup(
        mut self,
        main: Option<&[u8]>,
        stories: &[(&str, &[u8])],
    ) -> Result<(crate::document::Patch, crate::document::Diagnostics)> {
        for &(name, before) in stories {
            self.release_reviewed_content(Some(name), before)?;
        }
        if let Some(before) = main {
            self.release_reviewed_content(None, before)?;
        }
        let commit = self.into_inner()?.commit()?;
        let diagnostics = commit.diagnostics();
        Ok((commit.into_parts().1, diagnostics))
    }

    fn release_reviewed_content(&mut self, part: Option<&str>, before: &[u8]) -> Result<()> {
        let strict = self.is_strict()?;
        let mut old = references(before, strict, None)?;
        if let Some(name) = part {
            let owner = self.owner(Some(super::super::StoryTarget::Part(name)))?;
            return self.drop_released(&owner, &old.links);
        }
        let current = references(self.inner_mut()?.main_xml(), strict, Some(&old.links))?;
        old.links.retain(|id| !current.links.contains(id));
        if !old.links.is_empty() {
            self.drop_released_relationships(&old.links)?;
        }
        for (kind, mut ids, kept) in [
            (NoteKind::Footnote, old.footnotes, current.footnotes),
            (NoteKind::Endnote, old.endnotes, current.endnotes),
        ] {
            ids.retain(|id| !kept.contains(id));
            if !ids.is_empty() {
                self.remove_released_notes(kind, &ids)?;
            }
        }
        Ok(())
    }
}

impl crate::document::Snapshot {
    /// Reconcile this main part with a validated successor. Compound edits
    /// that also release notes still need the owning story editor.
    #[doc(hidden)]
    pub fn try_release_main(
        &self,
        graph: &litchi_opc::PreparedTopology,
    ) -> Option<litchi_opc::PreparedTopology> {
        let strict = self.word_namespace() == stories::word_namespace(true);
        let main = graph.main_document_part().ok()?;
        let mut old = references(self.xml_bytes(), strict, None).ok()?;
        let current = references(main.data().ok()?.as_bytes(), strict, Some(&old.links)).ok()?;
        if !old.footnotes.is_subset(&current.footnotes)
            || !old.endnotes.is_subset(&current.endnotes)
        {
            return None;
        }
        old.links.retain(|id| !current.links.contains(id));
        if old.links.is_empty() {
            return Some(graph.clone());
        }
        graph.try_release_relationships(main.partname(), &old.links)
    }
}
