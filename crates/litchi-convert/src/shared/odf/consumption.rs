//! Per-occurrence coverage of the source XML. Traversing a subtree or indexing
//! a style does not consume its contents. Each attribute has a separate bit.

use crate::{Category, FileFormat, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use roxmltree::{Document as Xml, Node as XmlNode};
use std::cell::Cell;

pub(crate) struct Document<'input> {
    pub(crate) xml: Xml<'input>,
    starts: Vec<u32>,
    bits: Vec<Cell<u64>>,
}

impl<'input> Document<'input> {
    pub(super) fn new(xml: Xml<'input>) -> Self {
        let mut count = 0;
        let starts = xml
            .descendants()
            .map(|n| {
                let start = count;
                // roxmltree limits the document and its attribute table to u32 indices.
                count += 1 + n.attributes().len();
                start as u32
            })
            .collect();
        Self {
            xml,
            starts,
            bits: vec![Cell::new(0); count.div_ceil(64)],
        }
    }

    fn bit(&self, n: XmlNode<'_, '_>, field: usize) -> (&Cell<u64>, u64) {
        let i = self.starts[n.id().get() as usize] as usize + field;
        (&self.bits[i / 64], 1 << (i % 64))
    }

    pub(crate) fn descendants(&self) -> impl DoubleEndedIterator<Item = Node<'_, 'input>> {
        self.xml.descendants().map(|raw| Node { raw, doc: self })
    }

    pub(crate) fn finish(
        &self,
        part: &'static str,
        format: FileFormat,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        for n in self.xml.descendants().filter(XmlNode::is_element) {
            let report = |rec: &mut Recorder<'_>, attr: Option<roxmltree::Attribute<'_, '_>>| {
                let name = |ns: Option<&str>, local: &str| {
                    // Keep diagnostics bounded even for very long extension namespace URIs.
                    let q: String = ns.unwrap_or("").chars().take(160).collect();
                    format!("{{{q}}}{}", local.chars().take(160).collect::<String>())
                };
                rec.dropped(
                    category(n, part, format),
                    Location::Document,
                    Reason::UnmappedOdf {
                        part,
                        element: name(n.tag_name().namespace(), n.tag_name().name()),
                        attribute: attr.map(|a| name(a.namespace(), a.name())),
                    },
                )
            };
            let consumed = |field| {
                let (bits, mask) = self.bit(n, field);
                bits.get() & mask != 0
            };
            if !consumed(0) && !structural(n, part) {
                report(rec, None)?;
            }
            for (i, a) in n.attributes().enumerate() {
                if !consumed(i + 1) && !irrelevant(n, a, part) {
                    report(rec, Some(a))?;
                }
            }
        }
        Ok(())
    }
}

#[derive(Clone, Copy)]
pub(crate) struct Node<'a, 'input> {
    pub(crate) raw: XmlNode<'a, 'input>,
    doc: &'a Document<'input>,
}

impl PartialEq for Node<'_, '_> {
    fn eq(&self, other: &Self) -> bool {
        self.raw == other.raw
    }
}
impl Eq for Node<'_, '_> {}
impl std::hash::Hash for Node<'_, '_> {
    fn hash<H: std::hash::Hasher>(&self, h: &mut H) {
        self.raw.hash(h);
    }
}

impl<'a, 'input> Node<'a, 'input> {
    fn mark(self, i: usize) {
        let (bits, mask) = self.doc.bit(self.raw, i);
        bits.set(bits.get() | mask);
    }
    pub(crate) fn consumed(self) -> Self {
        self.mark(0);
        self
    }
    fn wrap(self, raw: XmlNode<'a, 'input>) -> Self {
        Self { raw, doc: self.doc }
    }
    pub(crate) fn has_tag_name(self, name: (&str, &str)) -> bool {
        self.raw.has_tag_name(name)
    }
    pub(crate) fn attribute(self, (ns, key): (&str, &str)) -> Option<&'a str> {
        let (i, a) = self
            .raw
            .attributes()
            .enumerate()
            .find(|(_, a)| a.namespace() == Some(ns) && a.name() == key)?;
        self.mark(i + 1);
        Some(a.value())
    }
    pub(crate) fn is_element(&self) -> bool {
        self.raw.is_element()
    }
    pub(crate) fn is_text(&self) -> bool {
        self.raw.is_text()
    }
    pub(crate) fn text(self) -> Option<&'a str> {
        self.raw.text()
    }
    pub(crate) fn id(self) -> roxmltree::NodeId {
        self.raw.id()
    }
    pub(crate) fn tag_name(self) -> roxmltree::ExpandedName<'a, 'input> {
        self.raw.tag_name()
    }
    pub(crate) fn attributes(self) -> roxmltree::Attributes<'a, 'input> {
        self.raw.attributes()
    }
    pub(crate) fn parent(self) -> Option<Self> {
        self.raw.parent().map(|n| self.wrap(n))
    }
    pub(crate) fn children(self) -> impl DoubleEndedIterator<Item = Self> {
        self.raw.children().map(move |n| self.wrap(n))
    }
    pub(crate) fn descendants(self) -> impl DoubleEndedIterator<Item = Self> {
        self.raw.descendants().map(move |n| self.wrap(n))
    }
    pub(crate) fn ancestors(self) -> impl Iterator<Item = Self> {
        self.raw.ancestors().map(move |n| self.wrap(n))
    }
}

// Only scaffolding and producer bookkeeping are exempt. A child or attribute
// of an exempt element still needs its own disposition.
fn structural(n: XmlNode<'_, '_>, part: &str) -> bool {
    match (n.tag_name().namespace(), n.tag_name().name()) {
        (
            Some(OFFICENS),
            "document-content" | "document-styles" | "document-settings" | "document-meta" | "body"
            | "automatic-styles" | "styles" | "master-styles" | "font-face-decls" | "meta"
            | "settings",
        ) => true,
        (Some(OFFICENS), "scripts") => !n.children().any(|c| c.is_element()),
        (Some(METANS), "generator" | "document-statistic") => part == "meta.xml",
        _ => false,
    }
}

fn irrelevant(n: XmlNode<'_, '_>, a: roxmltree::Attribute<'_, '_>, part: &str) -> bool {
    match (a.namespace(), a.name()) {
        (Some(OFFICENS), "version") => n.parent().is_some_and(|p| p.is_root()),
        (
            Some(METANS),
            "page-count"
            | "table-count"
            | "cell-count"
            | "object-count"
            | "image-count"
            | "paragraph-count"
            | "word-count"
            | "character-count"
            | "non-whitespace-character-count"
            | "ole-object-count"
            | "draw-count",
        ) => part == "meta.xml" && n.has_tag_name((METANS, "document-statistic")),
        (Some(XLINKNS), "type") => {
            a.value() == "simple" && n.attribute((XLINKNS, "href")).is_some()
        },
        _ => false,
    }
}

fn category(n: XmlNode<'_, '_>, part: &str, format: FileFormat) -> Category {
    if part == "meta.xml" {
        return Category::Metadata;
    }
    if part == "settings.xml" {
        return Category::Settings;
    }
    for node in n.ancestors().filter(XmlNode::is_element) {
        let ns = node.tag_name().namespace();
        let tag = node.tag_name().name();
        let cat = match (ns, tag) {
            (Some(NUMBERNS), _) => Category::NumberFormats,
            (Some(CONFIGNS), _) => Category::Settings,
            (Some(PRESENTATIONNS), "notes") => Category::SpeakerNotes,
            (Some(OFFICENS), "annotation") => Category::Comments,
            (Some(TABLENS), "calculation-settings" | "iteration" | "null-date") => {
                Category::Calculation
            },
            (Some(TABLENS), "named-expressions" | "named-range" | "named-expression") => {
                Category::DefinedNames
            },
            (Some(STYLENS), "page-layout" | "page-layout-properties")
                if format == FileFormat::Ods =>
            {
                Category::PrintSettings
            },
            (Some(STYLENS), "text-properties") => Category::CharacterFormatting,
            (Some(STYLENS), "paragraph-properties") => Category::ParagraphFormatting,
            (Some(STYLENS), "master-page" | "master-styles") => Category::MastersLayouts,
            (Some(STYLENS), _) if format == FileFormat::Ods => Category::CellStyles,
            (Some(STYLENS), _) => Category::Styles,
            (Some(TABLENS), _) if format == FileFormat::Odp => Category::Tables,
            (Some(TABLENS), _) => Category::Cells,
            (Some(TEXTNS), "a") => Category::Hyperlinks,
            (Some(TEXTNS), _) => Category::Text,
            (Some(ANIMNS | SMILNS), _) => Category::Animations,
            (Some(DRAWNS), "image") => Category::Images,
            (Some(DRAWNS), _) => Category::Shapes,
            _ => continue,
        };
        return cat;
    }
    Category::Other
}
