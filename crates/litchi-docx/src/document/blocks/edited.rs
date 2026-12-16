//! Reuse the native paragraph spans for an already indexed, body of direct paragraphs and tables.

use super::{BlockEntry, BlockIndex, BlockKind, Blocks, Element, Index, NamespaceBindings};
use crate::document::{ElementStep, Operation, Patch, Snapshot};
use litchi_core::Position;
use litchi_ooxml_common::mce::mentions_namespace;
use std::sync::{Arc, OnceLock};

pub(super) struct ParagraphBody {
    pub(super) ranges:
        crate::document::transaction::ParagraphIndex<crate::document::transaction::Range>,
    pub(super) scope: NamespaceBindings,
    pub(super) section: Option<BlockEntry>,
    pub(super) para_ids: OnceLock<Box<[(u32, u32)]>>,
}

impl ParagraphBody {
    pub(super) fn get(&self, index: usize) -> Option<BlockEntry> {
        if index == self.ranges.len() {
            return self.section.clone();
        }
        let range = self.ranges.get(index)?;
        let ordinal = u32::try_from(index).ok()?;
        Some(BlockEntry {
            start: range.start,
            length: range.length,
            ordinal,
            direct: ordinal,
            kind: BlockKind::Paragraph,
            element: Element::Paragraph,
            wrapped: false,
            namespaces: Arc::clone(&self.scope),
        })
    }
}

impl Blocks {
    /// Whether this visible index proves that the snapshot's body contains
    /// ordinary direct paragraphs in one namespace scope and an optional final
    /// section. Paragraph positions then survive independent text edits and
    /// refer to the native paragraph axis after insertion, removal or movement.
    #[must_use]
    pub fn has_direct_paragraph_layout(&self, source: &Snapshot) -> bool {
        source.paragraph_body && self.has_direct_paragraph_axis(source)
    }

    /// Whether visible paragraph ordinals agree with the native direct
    /// paragraph positions, allowing intervening tables. Body child offsets
    /// (for example a move destination) need not be paragraph positions.
    #[must_use]
    pub fn has_direct_paragraph_axis(&self, source: &Snapshot) -> bool {
        if !std::ptr::eq(self.source.as_slice(), source.xml_bytes())
            && self.source.as_slice() != source.xml_bytes()
        {
            return false;
        }
        match &self.index {
            Index::Paragraphs(_) => true,
            Index::Full(index) => classify_source(index, source).is_some(),
        }
    }

    /// Reuse this main body's visible block index for a native paragraph edit.
    /// Returns `None` when the index, namespace scopes, or patch do not
    /// establish the same block classification as indexing the published XML.
    #[must_use]
    pub fn after_paragraph_edit(&self, patch: &Patch) -> Option<Self> {
        let source = patch.source();
        let target = patch.target();
        if !std::ptr::eq(self.source.as_slice(), source.xml_bytes())
            && self.source.as_slice() != source.xml_bytes()
        {
            return None;
        }
        let (scope, section) = match &self.index {
            Index::Full(index) => classify_source(index, source)?,
            Index::Paragraphs(body) => (&body.scope, body.section.as_ref()),
        };
        for operation in patch.operations() {
            let mut expected = BlockKind::Paragraph;
            let fragment = match operation {
                Operation::ReplaceElement { path, .. } if patch.operations().len() == 1 => {
                    let [
                        ElementStep::Table(table),
                        ElementStep::Row(_),
                        ElementStep::Cell(_),
                    ] = path.steps()
                    else {
                        return None;
                    };
                    let old = source.tables.get(table.get())?;
                    let new = target.tables.get(table.get())?;
                    if old.start != new.start
                        || source.table_count() != target.table_count()
                        || source.xml_bytes()[..old.start as usize]
                            != target.xml_bytes()[..new.start as usize]
                        || source.xml_bytes()[(old.start + old.length) as usize..]
                            != target.xml_bytes()[(new.start + new.length) as usize..]
                    {
                        return None;
                    }
                    expected = BlockKind::Table;
                    super::range_bytes(target.xml_bytes(), new.start, new.length)
                },
                Operation::InsertParagraphFragment { xml, .. } => xml.as_slice(),
                Operation::RemoveParagraphFragment { .. } => continue,
                Operation::ReplaceParagraphText { position, .. } => {
                    let (start, length) = target.paragraph_span(*position)?;
                    // A whole-document compaction may change the bytes outside
                    // the selected paragraph. Only reuse a literal single splice.
                    if patch.operations().len() != 1 {
                        return None;
                    }
                    let (old, old_len) = source.paragraph_span(*position)?;
                    if source.xml_bytes()[..old as usize] != target.xml_bytes()[..start as usize]
                        || source.xml_bytes()[(old + old_len) as usize..]
                            != target.xml_bytes()[(start + length) as usize..]
                    {
                        return None;
                    }
                    super::range_bytes(target.xml_bytes(), start, length)
                },
                _ => return None,
            };
            // Authored ordinary paragraphs keep their body's scope. A math-only
            // paragraph belongs to a different visible axis. An MCE binding
            // or local scope goes through the projection and full index.
            if fragment.windows(5).any(|bytes| bytes == b"xmlns")
                || mentions_namespace(fragment)
                || !has_kind(fragment, scope, expected)
            {
                return None;
            }
        }
        let mut section = section.cloned();
        if let Some(section) = &mut section {
            let start = u32::try_from(target.body_content_end()).ok()?;
            if super::range_bytes(&self.source, section.start, section.length)
                != super::range_bytes(target.xml_bytes(), start, section.length)
            {
                return None;
            }
            section.start = start;
        }
        if !target.tables.is_empty() {
            return mixed_blocks(target, scope, section);
        }
        Some(Self {
            source: target.shared_xml().ok()?,
            index: Index::Paragraphs(Arc::new(ParagraphBody {
                ranges: target.paragraphs.clone(),
                scope: Arc::clone(scope),
                section,
                para_ids: OnceLock::new(),
            })),
        })
    }
}

/// Merge the native ranges in document order. Paragraph insertions and
/// removals change both the offsets and the interleaving, but cannot change
/// a retained table's kind or its namespace bindings.
fn mixed_blocks(
    target: &Snapshot,
    scope: &NamespaceBindings,
    section: Option<BlockEntry>,
) -> Option<Blocks> {
    let mut entries = Vec::new();
    entries
        .try_reserve_exact(
            target.paragraph_count() + target.table_count() + usize::from(section.is_some()),
        )
        .ok()?;
    let mut counts = [0; BlockKind::COUNT];
    let mut paragraphs = target.paragraphs.iter().peekable();
    let mut tables = target.tables.iter().peekable();
    while paragraphs.peek().is_some() || tables.peek().is_some() {
        let (range, element) = match (paragraphs.peek(), tables.peek()) {
            (Some(p), Some(t)) if p.start < t.start => (paragraphs.next()?, Element::Paragraph),
            (_, Some(_)) => (tables.next()?, Element::Table),
            _ => (paragraphs.next()?, Element::Paragraph),
        };
        let kind = element.default_kind();
        let ordinal = counts[kind.slot()];
        counts[kind.slot()] += 1;
        entries.push(BlockEntry {
            start: range.start,
            length: range.length,
            ordinal,
            direct: ordinal,
            kind,
            element,
            wrapped: false,
            namespaces: Arc::clone(scope),
        });
    }
    if let Some(section) = section {
        counts[BlockKind::SectionProperties.slot()] = 1;
        entries.push(section);
    }
    let index =
        BlockIndex::from_entries(entries, counts, crate::parts::memo::RawPositions::Preserved)
            .ok()?;
    Some(Blocks::new(target.shared_xml().ok()?, Arc::new(index)))
}

/// Establish the correspondence once using the independently scanned visible
/// entries. All top-level captures must be the body's scope, so inserting a
/// paragraph cannot increase the block reader's namespace-capture charge.
/// Native layout validation bounds the element count and depth of each change.
fn classify_source<'a>(
    index: &'a BlockIndex,
    source: &Snapshot,
) -> Option<(&'a NamespaceBindings, Option<&'a BlockEntry>)> {
    if (!source.paragraph_body && source.tables.is_empty())
        || !index.positions.is_preserved()
        || mentions_namespace(source.xml_bytes())
        || source.xml_bytes().starts_with(b"\xef\xbb\xbf")
    {
        return None;
    }
    let scope = &index.entries.first()?.namespaces;
    let count = source.paragraph_count() + source.table_count();
    let (children, sections) = index.entries.split_at_checked(count)?;
    let section = match sections {
        [] => None,
        [section]
            if section.kind == BlockKind::SectionProperties
                && !section.wrapped
                && section.start as usize == source.body_content_end()
                && &section.namespaces == scope =>
        {
            Some(section)
        },
        _ => return None,
    };
    for entry in children {
        if entry.wrapped
            || entry.direct != entry.ordinal
            || (!Arc::ptr_eq(&entry.namespaces, scope) && &entry.namespaces != scope)
        {
            return None;
        }
        let ordinal = entry.ordinal as usize;
        let span = match entry.kind {
            BlockKind::Paragraph => source.paragraph_span(Position::new(ordinal))?,
            BlockKind::Table => {
                let range = source.tables.get(ordinal)?;
                (range.start, range.length)
            },
            _ => return None,
        };
        if span != (entry.start, entry.length) {
            return None;
        }
    }
    let first = children.first()?;
    let first = super::range_bytes(source.xml_bytes(), first.start, first.length);
    let mut reader = quick_xml::Reader::from_reader(first);
    let root = match reader.read_event().ok()? {
        quick_xml::events::Event::Start(tag) | quick_xml::events::Event::Empty(tag) => tag,
        _ => return None,
    };
    (!root
        .attributes_raw()
        .windows(5)
        .any(|bytes| bytes == b"xmlns"))
    .then_some((scope, section))
}

/// Scan just the changed fragment at its actual body depth with the original
/// namespace bindings. This runs the same XML, depth, attribute, character
/// and math-only classification checks as the full visible index.
fn has_kind(fragment: &[u8], scope: &NamespaceBindings, expected: BlockKind) -> bool {
    let Some((prefix, _)) = scope.iter().find(|(_, value)| {
        matches!(
            value.as_slice(),
            crate::namespace::WORDPROCESSINGML_NAMESPACE
                | crate::namespace::STRICT_WORDPROCESSINGML_NAMESPACE
        )
    }) else {
        return false;
    };
    let prefix = prefix.as_deref().unwrap_or_default();
    let mut xml = Vec::new();
    if xml
        .try_reserve(fragment.len().saturating_add(4 * prefix.len() + 48))
        .is_err()
    {
        return false;
    }
    let tag = |xml: &mut Vec<u8>, start: &[u8], local: &[u8]| {
        xml.extend_from_slice(start);
        if !prefix.is_empty() {
            xml.extend_from_slice(prefix);
            xml.push(b':');
        }
        xml.extend_from_slice(local);
        xml.push(b'>');
    };
    tag(&mut xml, b"<", b"document");
    tag(&mut xml, b"<", b"body");
    xml.extend_from_slice(fragment);
    tag(&mut xml, b"</", b"body");
    tag(&mut xml, b"</", b"document");
    super::scan::index(
        &xml,
        0,
        scope,
        super::ContainerRoot::Document,
        crate::parts::memo::RawPositions::Preserved,
    )
    .is_ok_and(
        |index| matches!(&*index.entries, [entry] if !entry.wrapped && entry.kind == expected),
    )
}
