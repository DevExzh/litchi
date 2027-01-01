//! Merge a checked style sheet into a customized Word template. All
//! offsets come from the same catalogs and scans used for normal edits.
use std::collections::{HashMap, HashSet};

use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};

use super::{Catalog, Entry, Result, StyleChange, Tree, qualified};
use crate::part_scan::Element;
use crate::styles::defaults;

fn bytes<'a>(xml: &'a [u8], element: &Element) -> &'a [u8] {
    &xml[element.start..element.end]
}

struct Part<'a> {
    xml: &'a [u8],
    tree: &'a Tree,
}

impl Part<'_> {
    fn scope(&self, index: usize) -> Result<InScopeNamespaces> {
        Ok(InScopeNamespaces::at_offset(
            self.xml,
            self.tree.elements[index].tag_end,
            &Limits::default(),
        )?)
    }

    fn bindings(&self, at: usize, source: &Self, from: usize) -> Result<InScopeNamespaces> {
        let inherited = source.scope(from)?;
        let known = self.scope(at)?;
        Ok(InScopeNamespaces::from_declarations(
            inherited
                .iter()
                .filter(|(prefix, uri)| known.namespace(prefix) != Some(*uri))
                .map(|(p, n)| (p.into(), n.into()))
                .collect(),
        ))
    }

    // Descend only through the two default containers and their property
    // lists. A direct property already defined by the target wins as a unit.
    fn complete(&self, at: usize, source: &Self, from: usize) -> Result<Vec<u8>> {
        let old = &self.tree.elements[at];
        if bytes(self.xml, old) == bytes(source.xml, &source.tree.elements[from]) {
            return Ok(bytes(self.xml, old).to_vec());
        }
        let scope = self.bindings(at, source, from)?;
        let mut children = Vec::new();
        let mut seen = HashSet::new();
        let mut start = old.tag_end;
        for index in self.tree.children(at) {
            let child = &self.tree.elements[index];
            let name = child.local.as_ref();
            if seen.insert(name)
                && child.depth <= 3
                && matches!(name, b"rPrDefault" | b"pPrDefault" | b"rPr" | b"pPr")
                && let Some(other) = source.tree.child(from, name)
            {
                children.extend_from_slice(&self.xml[start..child.start]);
                children.extend(self.complete(index, source, other)?);
                start = child.end;
            }
        }
        children.extend_from_slice(&self.xml[start..old.close]);
        for index in source.tree.children(from) {
            let child = &source.tree.elements[index];
            if seen.insert(child.local.as_ref()) {
                let xml =
                    scope.make_self_contained(bytes(source.xml, child), &Limits::default())?;
                if child.is(b"rPrDefault") {
                    children.splice(0..0, xml.iter().copied());
                } else {
                    children.extend_from_slice(&xml);
                }
            }
        }
        if children == self.xml[old.tag_end..old.close] {
            return Ok(bytes(self.xml, old).to_vec());
        }
        let name = std::str::from_utf8(&old.local)
            .map_err(|_| super::Error::InvalidFormat("invalid XML name".into()))?;
        Ok(defaults::fill(self.xml, old, name, &children))
    }
}

impl Catalog {
    /// The element of `kept` with the list of the incoming style, unless the
    /// style has a list of its own. Numbered headings depend on it.
    fn numbered(&self, kept: &Entry, source: &Self, entry: &Entry) -> Option<Vec<u8>> {
        let numbering = source.paragraph_properties(entry).ok()?.numbering?;
        let mut paragraph = self.paragraph_properties(kept).ok()?;
        if kept.kind != entry.kind || paragraph.numbering.replace(numbering).is_some() {
            return None;
        }
        // Edit the style alone: a full sheet may have thousands of them.
        let root = self.tree.root().ok()?;
        let open = &self.xml[root.start..root.tag_end];
        let close = format!("</{}>", qualified(&root.prefix, "styles"));
        let style = bytes(self.xml(), &self.tree.elements[kept.element]);
        let sheet = Self::from_xml([open, style, close.as_bytes()].concat().into()).ok()?;
        let change = StyleChange::default().with_paragraph(paragraph);
        let changed = sheet.with_changed(kept.id(), &change).ok()??;
        Some(changed[open.len()..changed.len() - close.len()].to_vec())
    }

    /// Complete the destination style sheet during a Word story import.
    /// The callback names each conflicting definition kept from the destination.
    /// Such a style still joins the incoming list if it has none.
    ///
    /// # Errors
    /// Returns an error if either style sheet cannot be read or a namespace
    /// binding cannot be carried to the destination.
    #[doc(hidden)]
    pub fn with_missing_styles(
        &self,
        source: &Self,
        conflict: &mut dyn FnMut(&str),
    ) -> Result<Option<Vec<u8>>> {
        let target = Part {
            xml: self.xml(),
            tree: &defaults::locate(self.xml(), 4)?,
        };
        let incoming = Part {
            xml: source.xml(),
            tree: &defaults::locate(source.xml(), 4)?,
        };
        let scope = target.bindings(0, &incoming, 0)?;
        let root = self.tree.root()?;
        let mut ids = HashMap::new();
        let mut names = HashMap::new();
        for (i, entry) in self.entries.iter().enumerate() {
            ids.entry(entry.id()).or_insert(i);
            if let Some(name) = entry.name() {
                names.entry(name).or_insert(i);
            }
        }
        let mut seen = HashSet::new();
        let mut added = Vec::new();
        let mut changed = Vec::new();
        for entry in &source.entries {
            let id = entry.id();
            let new = bytes(source.xml(), &source.tree.elements[entry.element]);
            if let Some(&at) = ids.get(id).or_else(|| names.get(entry.name()?)) {
                let kept = &self.entries[at];
                let old = &self.tree.elements[kept.element];
                if new != bytes(self.xml(), old) && seen.insert(kept.id()) {
                    conflict(kept.id());
                    if let Some(style) = self.numbered(kept, source, entry) {
                        changed.push((old.start, old.end, style));
                    }
                }
            } else if seen.insert(id) {
                added.extend_from_slice(&scope.make_self_contained(new, &Limits::default())?);
            }
        }
        let mut children = Vec::new();
        if let Some(from) = incoming.tree.child(0, b"docDefaults") {
            if let Some(at) = target.tree.child(0, b"docDefaults") {
                let old = &target.tree.elements[at];
                changed.push((old.start, old.end, target.complete(at, &incoming, from)?));
            } else {
                let new = bytes(source.xml(), &incoming.tree.elements[from]);
                children.extend_from_slice(&scope.make_self_contained(new, &Limits::default())?);
            }
        }
        changed.sort_unstable_by_key(|(start, ..)| *start);
        let mut start = root.tag_end;
        for (from, to, xml) in changed {
            children.extend_from_slice(&self.xml[start..from]);
            children.extend(xml);
            start = to;
        }
        children.extend_from_slice(&self.xml[start..root.close]);
        children.extend(added);
        if children == self.xml[root.tag_end..root.close] {
            return Ok(None);
        }
        let replacement = defaults::fill(self.xml(), root, "styles", &children);
        Ok(Some(crate::part_scan::splice(
            self.xml(),
            root.start,
            root.end,
            &replacement,
        )))
    }
}
