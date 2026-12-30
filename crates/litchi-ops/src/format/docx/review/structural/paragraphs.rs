//! Join paragraphs at the tracked marks removed by a review.

use super::{Index, R, splice, unsupported_kind};
use crate::Result;
use std::{
    collections::{HashMap, HashSet},
    ops::Range,
    sync::Arc,
};

/// Advance through the sorted edits once for all removed paragraph marks.
/// Paragraphs inside a discarded row or cell no longer need a join.
pub(super) fn surviving_paragraphs(
    mut starts: Vec<(usize, R, usize)>,
    edits: &[(Range<usize>, Vec<u8>)],
) -> HashMap<usize, (R, usize)> {
    // If an ordinary mark and a moved mark coincide, keep the move's
    // stricter requirement on the contents of the outgoing paragraph.
    starts.sort_unstable_by_key(|&(at, kind, _)| {
        (
            at,
            matches!(kind, R::ParagraphMarkMoveFrom | R::ParagraphMarkMoveTo),
        )
    });
    let mut edits = edits.iter().peekable();
    let (mut removed, mut added) = (0, 0);
    starts
        .into_iter()
        .filter_map(|(at, kind, start)| {
            while let Some((range, bytes)) = edits.next_if(|(range, _)| range.end <= at) {
                removed += range.len();
                added += bytes.len();
            }
            if edits.peek().is_some_and(|(range, _)| range.start <= at) {
                return None;
            }
            let paragraph = at.checked_sub(removed)?.checked_add(added)?;
            // Ordinary marks need their original location for diagnostics.
            // Only moves need a boundary in the edited paragraph.
            if matches!(kind, R::ParagraphMarkInsert | R::ParagraphMarkDelete) {
                return Some((paragraph, (kind, start)));
            }
            // The range marker itself is spliced out. Translate its position
            // through the edits in the prefix, including edits to the mark.
            let mut boundary = paragraph;
            if start > at {
                boundary += start - at;
                for (range, bytes) in edits.clone().take_while(|(range, _)| range.start < start) {
                    boundary = boundary
                        .checked_sub(range.len())?
                        .checked_add(bytes.len())?;
                }
            }
            Some((paragraph, (kind, boundary)))
        })
        .collect()
}

/// The paragraph mark carries the paragraph's formatting and identity. Move
/// only the preceding inline content into the paragraph whose mark survives.
pub(super) fn merge_paragraphs(
    xml: &Arc<Vec<u8>>,
    merge: &HashMap<usize, (R, usize)>,
    trial: &mut super::super::bulk::Trial,
) -> Result<Arc<Vec<u8>>> {
    let index = Index::read(xml, &HashMap::new(), true)?;
    let mut edits = Vec::new();
    let mut consumed = HashSet::new();
    'paragraphs: for (first, node) in index.elements.iter().enumerate() {
        if node.kind != "p" || !merge.contains_key(&node.start) || consumed.contains(&first) {
            continue;
        }
        let mut last = first;
        let mut target = first;
        let mut preceding = Vec::<(usize, R, Boundary)>::new();
        let mut empty_chain = true;
        while let Some(&(revision, start)) = merge.get(&index.elements[last].start) {
            // The move splices have already removed the outgoing runs.
            // A restored deletion or an untracked run must not become part
            // of the next paragraph when we remove the moved mark.
            if matches!(revision, R::ParagraphMarkMoveFrom | R::ParagraphMarkMoveTo)
                && !index.only_anchors(last, start..index.elements[last].tail)
            {
                return Err(unsupported_kind(
                    revision,
                    "the moved paragraph still contains content outside the moved runs",
                ));
            }
            empty_chain = empty_chain && index.blank(index.paragraph_content(last));
            let mut blocked = |error: crate::Error| -> Result<()> {
                let before = trial.blocked.len();
                for p in preceding.iter().map(|entry| entry.0).chain([last]) {
                    let (kind, at) = merge[&index.elements[p].start];
                    if matches!(kind, R::ParagraphMarkInsert | R::ParagraphMarkDelete) {
                        trial.blocked.push((at, error.clone()));
                    }
                }
                if trial.collect && trial.blocked.len() > before {
                    Ok(())
                } else {
                    Err(error)
                }
            };
            let following = match index.following_paragraph(last, revision, empty_chain) {
                // Only the mark is selected. If the following block cannot
                // take these runs, retain the independent revision in its
                // own paragraph until its text has also been reviewed.
                Err(error)
                    if error.code() == crate::Code::UnsupportedCapability
                        && preceding.is_empty()
                        && index.pending_only(last, revision) =>
                {
                    break;
                },
                Err(error) => {
                    blocked(error)?;
                    continue 'paragraphs;
                },
                Ok(result) => result,
            };
            let Some(boundary) = following else {
                // The final mark belongs to its story. There is no paragraph
                // across a cell, text box or document boundary to absorb it.
                if index.at_story_end(last) {
                    if preceding.is_empty() && index.removable_tail(last, merge) {
                        edits.push((node.range(), Vec::new()));
                        break;
                    }
                    // A prefix before a final move also stays in its story.
                    let para = &index.elements[last];
                    if matches!(revision, R::ParagraphMarkInsert | R::ParagraphMarkDelete)
                        || para
                            .parent
                            .is_some_and(|i| matches!(index.elements[i].kind, "body" | "story"))
                            && (!preceding.is_empty()
                                || !index.blank(index.paragraph_content(last)))
                    {
                        break;
                    }
                } else if empty_chain {
                    // Removing an empty chain leaves the following block
                    // intact, including any intervening range markers.
                    for (p, _, _) in preceding {
                        edits.push((index.elements[p].range(), Vec::new()));
                    }
                    edits.push((index.elements[last].range(), Vec::new()));
                    continue 'paragraphs;
                }
                blocked(unsupported_kind(
                    revision,
                    "cannot join this paragraph to a following paragraph in the same story",
                ))?;
                continue 'paragraphs;
            };
            consumed.insert(boundary.next);
            target = boundary.next_block;
            let p = last;
            last = boundary.next;
            preceding.push((p, revision, boundary));
        }
        let mut prefix = Vec::new();
        for (p, revision, boundary) in preceding {
            let content = index.paragraph_content(p);
            if boundary.block != p {
                if index.destination_rebinds(boundary.block, target) {
                    return Err(unsupported_kind(
                        revision,
                        "cannot preserve the scope of a block w:sdt",
                    ));
                }
                index.inline_control(p, boundary.block, &mut prefix);
            } else if !index.blank(content.clone()) {
                prefix.extend_from_slice(&index.lift_content(p, last, content)?);
            }
            edits.push((index.elements[boundary.block].range(), Vec::new()));
            for marker in boundary.markers.into_iter().flatten() {
                let range = index.elements[marker].range();
                prefix.extend_from_slice(&index.lift_content(marker, last, range.clone())?);
                edits.push((range, Vec::new()));
            }
        }
        if prefix.is_empty() && last == target {
            continue;
        }
        let survivor = &index.elements[last];
        if last != target || survivor.empty() {
            let mut out = xml[survivor.start..index.paragraph_content(last).start].to_vec();
            if survivor.empty() {
                out.truncate(out.len() - 2);
                out.push(b'>');
            }
            out.extend(prefix);
            if last != target {
                index.inline_control(last, target, &mut out);
            }
            out.extend_from_slice(b"</");
            out.extend_from_slice(&xml[survivor.name.clone()]);
            out.push(b'>');
            edits.push((index.elements[target].range(), out));
        } else {
            let at = index.paragraph_content(last).start;
            edits.push((at..at, prefix));
        }
    }
    if let Some((_, error)) = trial.blocked.first() {
        return Err(error.clone());
    }
    if edits.is_empty() {
        Ok(xml.clone())
    } else {
        splice(xml, edits, trial.budget)
    }
}

/// The block containing a paragraph can itself be a single-paragraph
/// content control. Word keeps the control around just its own runs.
struct Boundary {
    block: usize,
    markers: [Range<usize>; 2],
    next: usize,
    next_block: usize,
}

pub(super) fn role(local: &[u8]) -> Option<&'static str> {
    Some(match local {
        b"sdt" => "sdt",
        b"sectPr" => "sectPr",
        b"txbxContent" | b"footnote" | b"endnote" | b"comment" | b"hdr" | b"ftr" => "story",
        b"sdtContent" => "sdtContent",
        b"customXml" => "customXml",
        b"ins" => "ins",
        b"del" => "del",
        name if litchi_docx::revision::authoring::is_paragraph_anchor(name) => "anchor",
        _ => return None,
    })
}

impl Index<'_> {
    fn blank(&self, range: Range<usize>) -> bool {
        self.xml[range].iter().all(u8::is_ascii_whitespace)
    }

    fn pending_only(&self, p: usize, revision: R) -> bool {
        let kind = match revision {
            R::ParagraphMarkInsert => "ins",
            R::ParagraphMarkDelete => "del",
            _ => return false,
        };
        self.only_anchors_or(p, self.paragraph_content(p), kind)
    }

    fn only_anchors(&self, parent: usize, content: Range<usize>) -> bool {
        self.only_anchors_or(parent, content, "")
    }

    fn only_anchors_or(&self, parent: usize, mut content: Range<usize>, pending: &str) -> bool {
        for i in self.children(parent) {
            let node = &self.elements[i];
            if node.start >= content.end {
                break;
            }
            if node.end <= content.start {
                continue;
            }
            if !self.blank(content.start..node.start)
                || (node.kind != pending
                    && (node.kind != "anchor" || !self.blank(node.head..node.tail)))
            {
                return false;
            }
            content.start = node.end;
        }
        self.blank(content)
    }

    fn inline_control(&self, p: usize, block: usize, out: &mut Vec<u8>) {
        let wrapper = &self.elements[block];
        let para = &self.elements[p];
        out.extend_from_slice(&self.xml[wrapper.start..para.start]);
        out.extend_from_slice(&self.xml[self.paragraph_content(p)]);
        out.extend_from_slice(&self.xml[para.end..wrapper.end]);
    }

    fn at_story_end(&self, mut p: usize) -> bool {
        loop {
            let para = &self.elements[p];
            let Some(parent) = para.parent else {
                return false;
            };
            let owner = &self.elements[parent];
            let mut end = para.end;
            for node in &self.elements[para.after..owner.after] {
                if node.parent != Some(parent) || !self.blank(end..node.start) {
                    return false;
                }
                if owner.kind == "body" && node.kind == "sectPr" {
                    return self.blank(node.end..owner.tail);
                }
                if node.kind != "anchor" {
                    return false;
                }
                end = node.end;
            }
            if !self.blank(end..owner.tail) {
                return false;
            }
            match owner.kind {
                "sdtContent" => {
                    let Some(sdt) = owner.parent.filter(|&i| self.elements[i].kind == "sdt") else {
                        return false;
                    };
                    p = sdt;
                },
                "customXml" => p = parent,
                kind => return matches!(kind, "tc" | "body" | "story"),
            }
        }
    }

    fn removable_tail(&self, p: usize, merge: &HashMap<usize, (R, usize)>) -> bool {
        let para = &self.elements[p];
        let Some(parent) = para.parent else {
            return false;
        };
        // Never remove the only paragraph in a cell. Moving the last one
        // would also move its cell boundary.
        if !matches!(
            (
                self.elements[parent].kind,
                merge.get(&para.start).map(|entry| entry.0)
            ),
            ("tc", Some(R::ParagraphMarkDelete))
                | (
                    "body",
                    Some(R::ParagraphMarkMoveFrom | R::ParagraphMarkMoveTo)
                )
        ) || !self.blank(self.paragraph_content(p))
        {
            return false;
        }
        self.children(parent)
            .take_while(|&j| j < p)
            .last()
            .is_some_and(|j| {
                self.elements[j].kind == "p" && !merge.contains_key(&self.elements[j].start)
            })
    }

    fn control_paragraph(&self, sdt: usize, revision: R) -> Result<usize> {
        let unsupported = || unsupported_kind(revision, "cannot join across this block w:sdt");
        let content = self.child(sdt, "sdtContent").ok_or_else(unsupported)?;
        let p = self.child(content, "p").ok_or_else(unsupported)?;
        let c = &self.elements[content];
        let node = &self.elements[p];
        if !self.only_anchors(content, c.head..node.start)
            || !self.only_anchors(content, node.end..c.tail)
            || [sdt, content, p]
                .iter()
                .any(|&j| self.declares_namespaces(j))
        {
            return Err(unsupported());
        }
        Ok(p)
    }

    fn following_paragraph(
        &self,
        p: usize,
        revision: R,
        empty_chain: bool,
    ) -> Result<Option<Boundary>> {
        let elements = &self.elements;
        let mut block = p;
        let mut owner = &elements[p];
        if let Some(parent) = owner.parent
            && matches!(elements[parent].kind, "sdtContent" | "customXml")
            && elements[owner.after..elements[parent].after]
                .iter()
                .all(|n| n.kind == "anchor")
        {
            if self.at_story_end(p) {
                return Ok(None);
            }
            match elements[parent].kind {
                "sdtContent" => {
                    block = self.parent(parent, "sdt", revision)?;
                    self.control_paragraph(block, revision)?;
                    owner = &elements[block];
                },
                "customXml" => {
                    return Err(unsupported_kind(
                        revision,
                        "joining would discard a block w:customXml",
                    ));
                },
                _ => {},
            }
        }
        let mut next = owner.after;
        let mut ordinal = owner.ordinal + 1;
        while let Some(sibling) = elements.get(next) {
            if sibling.parent_start != owner.parent_start || sibling.ordinal != ordinal {
                break;
            }
            if sibling.kind == "anchor"
                && sibling.after == next + 1
                && self.blank(sibling.head..sibling.tail)
            {
                next += 1;
                ordinal += 1;
                continue;
            }
            let mut markers = [owner.after..next, 0..0];
            // A mark before a table joins only into the first cell.
            let next_block = if sibling.kind == "tbl" {
                let Some(cell) = self.child(next, "tr").and_then(|row| self.child(row, "tc"))
                else {
                    break;
                };
                let mut blocks = self.children(cell).peekable();
                let mut ordinal =
                    usize::from(blocks.next_if(|&i| elements[i].kind == "tcPr").is_some());
                // Word puts the incoming text before the first bookmark
                // in the cell, inside the surviving paragraph.
                let Some(&start) = blocks.peek() else { break };
                while blocks
                    .next_if(|&i| {
                        let n = &elements[i];
                        n.ordinal == ordinal
                            && n.kind == "anchor"
                            && n.after == i + 1
                            && self.blank(n.head..n.tail)
                    })
                    .is_some()
                {
                    ordinal += 1;
                }
                let Some(first) = blocks.next().filter(|&i| elements[i].ordinal == ordinal) else {
                    break;
                };
                markers[1] = start..first;
                first
            } else {
                next
            };
            if empty_chain && matches!(elements[next_block].kind, "sdt" | "customXml") {
                return Ok(None);
            }
            let next = match elements[next_block].kind {
                "p" => next_block,
                "sdt" => self.control_paragraph(next_block, revision)?,
                "customXml" => {
                    return Err(unsupported_kind(
                        revision,
                        "joining would discard a block w:customXml",
                    ));
                },
                _ => break,
            };
            return Ok(Some(Boundary {
                block,
                markers,
                next,
                next_block,
            }));
        }
        Ok(None)
    }
}
