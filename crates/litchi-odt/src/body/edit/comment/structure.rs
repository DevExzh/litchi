//! A structural edit can separate the two markers of a comment. Locate
//! them in the finished order while the source ranges of copies are known.

use super::super::{NodeEdit, Replacement, layout, normalize_tag, start_tag_range};
use super::{Body, Kind, Node, Range, Result, Splice, invalid};
use super::{Ns, scope::Destination, xml};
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

    fn destination(&self, at: usize, out: &[Splice]) -> Destination {
        let i = self.blocks.partition_point(|b| b.0 <= at);
        if i > 0 {
            let (start, end, dest, base) = self.blocks[i - 1];
            if at < end && dest != 0 {
                let splice = &out[dest - 1].range;
                // A nonempty replacement with a prefix before the copy
                // expands an empty parent. Its own declarations apply.
                let inside = !splice.is_empty() && base != 0;
                let target = splice.start + usize::from(inside);
                return Destination {
                    at,
                    copy: Some((start, target)),
                };
            }
        }
        Destination { at, copy: None }
    }

    // A marker can change scope even when the pair stays in order.
    fn moved(
        &self,
        body: Body<'_>,
        out: &[Splice],
        range: Range<usize>,
        update: Option<Splice>,
    ) -> Option<Splice> {
        let dest = self.destination(range.start, out);
        if dest.copy.is_none() {
            return update;
        }
        let mut bytes = body.content()[range.clone()].to_owned();
        if let Some(edit) = update {
            bytes.replace_range(..edit.range.len(), &edit.bytes);
        }
        dest.carry(body, range.clone(), &mut bytes);
        Some(Splice {
            range,
            bytes,
            start_tag: false,
        })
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
    ) -> Result<()> {
        if self.blocks.is_empty()
            || (body.tree().comment_ends.is_empty() && !body.content().contains("annotation"))
        {
            return Ok(());
        }
        self.blocks.sort_unstable();
        let mut changes = Vec::new();
        for note in body.nodes().filter(|n| n.kind() == Kind::Annotation) {
            if self.deleted(note, out, edits) {
                continue;
            }
            let updated = self.reparent(note, out, edits);
            let Some((_, end)) = note.comment_end() else {
                changes.extend(self.moved(body, out, note.range(), updated));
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
                changes.extend(self.moved(body, out, start, updated));
                changes.extend(self.moved(body, out, end, None));
                continue;
            }
            // Keep the marker in the untouched block. If both moved,
            // keep the annotation itself. Its metadata travels with it.
            let keep_end = a.is_none() || !moved_point && b.is_some_and(|p| p.1 == usize::MAX);
            let mut pair = note.xml().to_owned();
            if let Some(change) = updated {
                pair.replace_range(..change.range.len(), &change.bytes);
            }
            let dest = self.destination(if keep_end { end.start } else { start.start }, out);
            dest.carry(body, start.clone(), &mut pair);
            let mut close = body.content()[end.clone()].to_owned();
            dest.carry(body, end.clone(), &mut close);
            pair.push_str(&close);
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
