//! A structural edit can separate the two markers of a comment. Locate
//! them in the finished order while the source ranges of copies are known.

use super::super::{NodeEdit, Replacement, layout, normalize_tag, start_tag_range};
use super::{Body, Kind, Node, Range, Result, Splice, invalid};
use super::{Ns, xml};
use std::collections::BTreeMap;

#[derive(Default)]
pub(in crate::body::edit) struct Moves {
    // Source start and end, destination splice plus one, offset in its bytes.
    // Zero denotes a deletion. A move has both entries for the same range.
    blocks: Vec<(usize, usize, usize, usize)>,
}

impl Moves {
    pub(in crate::body::edit) fn removed(&mut self, range: Range<usize>) {
        self.blocks.push((range.start, range.end, 0, 0));
    }

    pub(in crate::body::edit) fn copied(
        &mut self,
        range: &Range<usize>,
        splice: usize,
        offset: usize,
    ) {
        self.blocks
            .push((range.start, range.end, splice + 1, offset));
    }

    /// The position in final order. Inserted fragments precede a source
    /// element at the same byte. Deleted content has no position.
    fn position(&self, at: usize, out: &[Splice]) -> Option<(usize, usize)> {
        let i = self.blocks.partition_point(|b| b.0 <= at);
        if i > 0 {
            let (start, end, dest, base) = self.blocks[i - 1];
            if at < end {
                return Some((out[dest.checked_sub(1)?].range.start, base + at - start));
            }
        }
        Some((at, usize::MAX))
    }

    fn deleted(&self, n: Node<'_>, out: &[Splice], edits: &BTreeMap<u32, NodeEdit>) -> bool {
        self.position(n.range().start, out).is_none()
            && (matches!(
                edits.get(&n.id().0).and_then(|e| e.replacement.as_ref()),
                Some(Replacement::Remove)
            ) || n
                .comment_end()
                .is_none_or(|(_, r)| self.position(r.start, out).is_none()))
    }

    /// Follow only deleted ancestors. Missing links and cycles end a thread.
    fn reparent(
        &self,
        note: Node<'_>,
        out: &[Splice],
        edits: &BTreeMap<u32, NodeEdit>,
    ) -> Option<Splice> {
        let body = note.body();
        let mut parent = body.comment(note.parent_comment_id()?)?;
        if !self.deleted(parent, out, edits) {
            return None;
        }
        let mut name = None;
        let mut seen = std::collections::HashSet::new();
        while seen.insert(parent.id().0) {
            let Some(next) = parent.parent_comment_id().and_then(|id| body.comment(id)) else {
                break;
            };
            if next.id() == note.id() {
                break;
            }
            if !self.deleted(next, out, edits) {
                name = next.raw_attribute(Ns::Office, "name");
                break;
            }
            parent = next;
        }
        let mut bytes = normalize_tag(note.start_tag());
        for ns in [Ns::Office, Ns::Loext] {
            if let Some((key, _)) = note.field(ns, "parent-name")
                && let Some((all, value)) = xml::attribute_span(&bytes, key)
            {
                if let Some(name) = &name {
                    let mut escaped = String::new();
                    xml::escape_into(&mut escaped, name);
                    bytes.replace_range(value, &escaped);
                } else {
                    bytes.replace_range(all.start - 1..all.end, "");
                }
            }
        }
        Some(Splice {
            range: start_tag_range(note),
            bytes,
            start_tag: !note.is_empty_element(),
        })
    }

    pub(in crate::body::edit) fn repair(
        mut self,
        body: Body<'_>,
        edits: &BTreeMap<u32, NodeEdit>,
        out: &mut Vec<Splice>,
        removed_ends: &mut [Range<usize>],
    ) -> Result<()> {
        if self.blocks.is_empty()
            || (body.tree().comment_ends.is_empty() && !body.content().contains("annotation"))
        {
            return Ok(());
        }
        self.blocks.sort_unstable();
        if body.has_rebound_prefixes() {
            // Keep the original removals and copies only if the actual
            // endpoints survive together. Never try to relocate one.
            for &(start, end, dest, base) in &self.blocks {
                if dest != 0 && body.content()[start..end].contains("annotation") {
                    let target = &out[dest - 1].range;
                    // A copy following an opening tag expands an empty parent.
                    let inside = usize::from(!target.is_empty() && base != 0);
                    check_copy(body.content(), start..end, target.start + inside)?;
                }
            }
            removed_ends.sort_unstable_by_key(|r| r.start);
            return check_ranges(body, |at| {
                if removed_ends.binary_search_by_key(&at, |r| r.start).is_ok() {
                    return None;
                }
                self.position(at, out)
            });
        }
        let mut changes = Vec::new();
        for note in body.nodes().filter(|n| n.kind() == Kind::Annotation) {
            if self.deleted(note, out, edits) {
                continue;
            }
            let updated = self.reparent(note, out, edits);
            let Some((_, end)) = note.comment_end() else {
                changes.extend(updated);
                continue;
            };
            let start = note.range();
            let a = self.position(start.start, out);
            let b = self.position(end.start, out);
            let moved_point = start.end == end.start
                && edits
                    .get(&note.id().0)
                    .is_some_and(|e| e.replacement.is_some());
            if let (Some(a), Some(b)) = (a, b)
                && a < b
                && !moved_point
            {
                changes.extend(updated);
                continue;
            }
            // Keep the marker in the untouched block. If both moved,
            // keep the annotation itself. Its metadata travels with it.
            let keep_end = a.is_none() || !moved_point && b.is_some_and(|p| p.1 == usize::MAX);
            let mut pair = note.xml().to_owned();
            if let Some(change) = updated {
                pair.replace_range(..change.range.len(), &change.bytes);
            }
            pair.push_str(&body.content()[end.clone()]);
            if a.is_some() {
                changes.push(Splice {
                    range: start,
                    bytes: if keep_end {
                        String::new()
                    } else {
                        std::mem::take(&mut pair)
                    },
                    start_tag: false,
                });
            }
            if b.is_some() {
                changes.push(Splice {
                    range: end,
                    bytes: pair,
                    start_tag: false,
                });
            }
        }
        self.publish(changes, out)
    }

    /// Translate edits inside a moved subtree into that copy's coordinates.
    /// Assemble each copy once, including when many comments cross its edge.
    fn publish(self, changes: Vec<Splice>, out: &mut Vec<Splice>) -> Result<()> {
        // Destination numbers already index the output splices. Allocate
        // the lists only for moves that require a change inside a copy.
        let mut nested = Vec::<Vec<Splice>>::new();
        for mut change in changes {
            let at = change.range.start;
            let i = self.blocks.partition_point(|b| b.0 <= at);
            if i > 0 {
                let (start, end, dest, base) = self.blocks[i - 1];
                if at < end {
                    if dest != 0 {
                        let pos = base + at - start;
                        change.range = pos..pos + change.range.len();
                        if nested.len() < dest {
                            nested.resize_with(dest, Vec::new);
                        }
                        nested[dest - 1].push(change);
                    }
                    continue;
                }
            }
            out.push(change);
        }
        for (i, mut list) in nested.into_iter().enumerate() {
            if list.is_empty() {
                continue;
            }
            super::super::named::sort_splices(&mut list);
            let mut last = 0;
            for edit in &list {
                if edit.range.start < last || out[i].bytes.get(edit.range.clone()).is_none() {
                    return Err(invalid("overlapping ODT comment markers"));
                }
                last = edit.range.end;
            }
            out[i].bytes = layout::candidate(&out[i].bytes, &list)
                .ok_or_else(|| invalid("ODT comment copy exceeds the content limit"))?;
        }
        Ok(())
    }
}

/// For structural edits in an unusual document, the root-based index
/// cannot prove which endpoints will be deleted. Check expanded names
/// against the proposed splices without exposing any inferred ranges.
fn check_ranges(body: Body<'_>, position: impl Fn(usize) -> Option<(usize, usize)>) -> Result<()> {
    use quick_xml::{events::Event, name::ResolveResult};
    let office = |ns: ResolveResult<'_>| matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == Ns::Office.uri().as_bytes());
    let xml = body.content();
    let mut reader = quick_xml::NsReader::from_str(xml);
    let mut starts = std::collections::HashMap::new();
    loop {
        let tag = match reader.read_event().map_err(|_| refusal())? {
            Event::Start(t) | Event::Empty(t) => t,
            Event::Eof => return Ok(()),
            _ => continue,
        };
        let end = match tag.local_name().as_ref() {
            b"annotation" => false,
            b"annotation-end" => true,
            _ => continue,
        };
        let resolver = reader.resolver();
        if !office(resolver.resolve_element(tag.name()).0) {
            continue;
        }
        let at = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        for attr in tag.attributes().with_checks(false) {
            let attr = attr.map_err(|_| refusal())?;
            let (ns, key) = resolver.resolve_attribute(attr.key);
            if key.as_ref() != b"name" || !office(ns) {
                continue;
            }
            let name = xml::unescape(std::str::from_utf8(&attr.value).map_err(|_| refusal())?);
            let here = position(at);
            if !end {
                starts.insert(name.into_owned(), here);
            } else if let Some(start) = starts.remove(name.as_ref()) {
                match (start, here) {
                    (None, None) => {},
                    (Some(a), Some(b)) if a < b => {},
                    _ => return Err(refusal()),
                }
            }
            break;
        }
    }
}

fn refusal() -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(
        RefusalKind::UnsupportedContent,
        "odt.comment.range",
        "this ODT document gives namespace prefixes a second meaning",
    ))
}

/// A safe legacy move keeps the expanded name of every element and
/// attribute, including producer extensions, inside the copied block.
fn check_copy(xml: &str, range: Range<usize>, to: usize) -> Result<()> {
    use quick_xml::{events::Event, name::NamespaceResolver};
    fn context(xml: &str, at: usize) -> Result<NamespaceResolver> {
        let mut scope = NamespaceResolver::default();
        let mut reader = quick_xml::Reader::from_str(xml);
        let offsets = crate::core::private::XmlOffsets::new(xml);
        while offsets.position(reader.buffer_position())? < at {
            match reader.read_event().map_err(|_| refusal())? {
                Event::Start(tag) => scope.push(&tag).map_err(|_| refusal())?,
                Event::Empty(tag) if offsets.position(reader.buffer_position())? > at => {
                    scope.push(&tag).map_err(|_| refusal())?
                },
                Event::End(_) => scope.pop(),
                Event::Eof => return Err(refusal()),
                _ => {},
            }
        }
        Ok(scope)
    }
    let mut before = context(xml, range.start)?;
    let mut after = context(xml, to)?;
    let mut reader = quick_xml::Reader::from_str(&xml[range]);
    loop {
        let event = reader.read_event().map_err(|_| refusal())?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                before.push(tag).map_err(|_| refusal())?;
                after.push(tag).map_err(|_| refusal())?;
                if before.resolve_element(tag.name()) != after.resolve_element(tag.name()) {
                    return Err(refusal());
                }
                for attr in tag.attributes().with_checks(false) {
                    let key = attr.map_err(|_| refusal())?.key;
                    if before.resolve_attribute(key) != after.resolve_attribute(key) {
                        return Err(refusal());
                    }
                }
                if matches!(event, Event::Start(_)) {
                    continue;
                }
            },
            Event::End(_) => {},
            Event::Eof => return Ok(()),
            _ => continue,
        }
        before.pop();
        after.pop();
    }
}
