//! Join paragraphs at the tracked marks removed by a review.

use super::{Index, splice};
use crate::Result;
use std::{
    collections::{HashMap, HashSet},
    ops::Range,
    sync::Arc,
};

/// Advance through the sorted edits once for all removed paragraph marks.
/// Paragraphs inside a discarded row or cell no longer need a join.
pub(super) fn surviving_paragraphs(
    mut starts: Vec<usize>,
    edits: &[(Range<usize>, Vec<u8>)],
) -> HashSet<usize> {
    starts.sort_unstable();
    let mut edits = edits.iter().peekable();
    let (mut removed, mut added) = (0, 0);
    starts
        .into_iter()
        .filter_map(|at| {
            while let Some((range, bytes)) = edits.next_if(|(range, _)| range.end <= at) {
                removed += range.len();
                added += bytes.len();
            }
            if edits.peek().is_some_and(|(range, _)| range.start <= at) {
                return None;
            }
            at.checked_sub(removed)?.checked_add(added)
        })
        .collect()
}

/// The paragraph mark carries the paragraph's formatting and identity. Move
/// only the preceding inline content into the paragraph whose mark survives.
pub(super) fn merge_paragraphs(
    xml: &Arc<Vec<u8>>,
    merge: &HashSet<usize>,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let index = Index::read(xml, &HashMap::new(), true)?;
    let mut edits = Vec::new();
    let mut consumed = HashSet::new();
    for (first, node) in index.elements.iter().enumerate() {
        if node.kind != "p" || !merge.contains(&node.start) || consumed.contains(&first) {
            continue;
        }
        let mut last = first;
        let mut preceding = Vec::new();
        while merge.contains(&index.elements[last].start) {
            let Some(next) = index.following_paragraph(last) else {
                break;
            };
            preceding.push(last);
            consumed.insert(next);
            last = next;
        }
        let mut prefix = Vec::new();
        for p in preceding {
            let content = index.paragraph_content(p);
            if !xml[content.clone()].iter().all(u8::is_ascii_whitespace) {
                prefix.extend_from_slice(&index.lift_content(p, last, content)?);
            }
            edits.push((index.elements[p].range(), Vec::new()));
        }
        if prefix.is_empty() {
            continue;
        }
        let survivor = &index.elements[last];
        if survivor.empty() {
            let mut out = xml[survivor.start..survivor.end - 2].to_vec();
            out.push(b'>');
            out.extend(prefix);
            out.extend_from_slice(b"</");
            out.extend_from_slice(&xml[survivor.name.clone()]);
            out.push(b'>');
            edits.push((survivor.range(), out));
        } else {
            let at = index.paragraph_content(last).start;
            edits.push((at..at, prefix));
        }
    }
    if edits.is_empty() {
        Ok(xml.clone())
    } else {
        splice(xml, edits, budget)
    }
}

impl Index<'_> {
    fn following_paragraph(&self, p: usize) -> Option<usize> {
        let owner = &self.elements[p];
        let next = owner.after;
        let sibling = self.elements.get(next)?;
        if sibling.parent_start != owner.parent_start || sibling.ordinal != owner.ordinal + 1 {
            return None;
        }
        match sibling.kind {
            "p" => Some(next),
            // Word joins a mark immediately before a table into its first
            // cell. A cell's own final paragraph cannot cross a cell boundary.
            "tbl" => {
                let cell = self.child(self.child(next, "tr")?, "tc")?;
                let first = self.children(cell).next()?;
                (self.elements[first].kind == "p").then_some(first)
            },
            _ => None,
        }
    }
}
