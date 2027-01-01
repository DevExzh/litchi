//! A partial range stays at the cut. Paired markers immediately outside
//! a block enclose the block, including the paragraph mark after its text.
use super::super::{
    Docx, DocxEditor, Kind, Node,
    element::element_path,
    main_part::splice,
    write::{Commit, WorkEdit},
};
use super::transfer;
use super::transfer::refusal;
use super::{Placement, Result, Selection, move_anchor};
use crate::{Code, Error};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::document::{BodyAnchor, BodyBlock, ElementPath, ElementStep, Snapshot};
use litchi_ooxml_common::{
    mce::InScopeNamespaces, private::in_scope_declarations, xml::attributes::BytesStartExt as _,
};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use std::{collections::HashMap, ops::Range, sync::Arc};

#[inline(never)]
fn possible(xml: &[u8]) -> bool {
    [b"Start".as_slice(), b"End", b"commentReference"]
        .iter()
        .any(|name| memchr::memmem::find(xml, name).is_some())
}

// Fully external pairs stay outside the element (a table and an empty
// paragraph have no run slot). An end paired with an internal start is
// temporarily inside so native edits can validate the complete range.
#[derive(Default)]
pub(super) struct Boundary {
    before: Vec<u8>,
    after: Vec<u8>,
    temporary: usize,
    // No paste follows a deletion. The reference owns the comment entry.
    removed_comments: Option<Vec<u32>>,
}

enum Slot {
    Drop,
    At(usize),
    Outside(usize, bool),
    Tail(usize, usize),
}

pub(super) struct Cut {
    pub(super) prepared: Commit,
    paths: [ElementPath; 2],
    body: Option<(litchi_core::Position, BodyAnchor)>,
    boundaries: [Boundary; 2],
}

impl Cut {
    #[inline(never)]
    pub(super) fn prepare(
        doc: &Docx,
        editor: &DocxEditor,
        first: &Node<'_>,
        second: Option<&Node<'_>>,
        placement: Option<&Placement<'_>>,
        budget: usize,
    ) -> Result<Option<Self>> {
        if !matches!(
            first.kind,
            Kind::Paragraph | Kind::Table | Kind::Row | Kind::Sdt | Kind::Cell
        ) || second
            .is_some_and(|b| b.kind != first.kind || b.address.steps() == first.address.steps())
        {
            return Ok(None);
        }
        let source = editor.transfer_source()?;
        if !possible(source.xml_bytes()) {
            return Ok(None);
        }
        let paths = [
            element_path(first)?,
            second.map(element_path).transpose()?.unwrap_or_default(),
        ];
        let body = if let Some(placement) = placement
            && let Ok(Selection::Paragraph(pos)) = Selection::from_node(first)
            && let Ok(anchor) = move_anchor(doc, first, pos, placement)
        {
            Some((pos, anchor))
        } else {
            None
        };
        let slot = match body {
            Some((_, anchor)) => source.paste_boundary(anchor)?,
            None => None,
        };
        let mut boundaries = [Boundary::default(), Boundary::default()];
        let removing = second.is_none() && placement.is_none();
        boundaries[0].removed_comments = removing.then(Vec::new);
        let Some(after) = cut(
            &source,
            &paths[..1 + usize::from(second.is_some())],
            &mut boundaries,
            slot.as_ref().map(|(range, _)| range),
            budget,
        )?
        else {
            return Ok(None);
        };
        doc.edit_policy()?;
        let prepared = doc.publish_parts(
            (source.shared_xml()?, after),
            usize::from(!removing),
            false,
            Vec::new(),
            budget,
            (None, Some(&source)),
        )?;
        Ok(Some(Self {
            prepared,
            paths,
            boundaries,
            body: body.map(|(pos, anchor)| {
                (
                    pos,
                    slot.map_or(anchor, |(_, p)| BodyAnchor::Before(BodyBlock::Paragraph(p))),
                )
            }),
        }))
    }

    // The native deletion still checks sections, fields, locked controls
    // and the final paragraph of a table cell.
    pub(super) fn remove(self, budget: usize) -> Result<Commit> {
        let file = self.prepared.file();
        let editor = file.edit_with_snapshot_budget(budget)?;
        let [boundary, _] = self.boundaries;
        let comments = boundary.removed_comments.unwrap_or_default();
        let mut edit = if comments.is_empty() {
            WorkEdit::from(editor)?
        } else {
            WorkEdit::from(file.eager_editor(editor)?)?
        };
        if let WorkEdit::Eager(eager) = &mut edit {
            for id in comments {
                eager.remove_comment(id)?;
            }
        }
        edit.remove_element_at(&self.paths[0])?;
        let removed = edit.commit(file)?;
        self.prepared.with_overrides(removed)
    }

    // The native move validates a complete pair inside its block. Move the
    // trailing markers back across the paragraph break at the exact slot
    // returned by that edit. A swap exchanges the original physical slots.
    #[inline(never)]
    pub(super) fn finish(
        mut self,
        moved: Commit,
        to: Option<ElementPath>,
        budget: usize,
    ) -> Result<Commit> {
        if self
            .boundaries
            .iter()
            .all(|b| b.temporary == 0 && b.before.is_empty() && b.after.is_empty())
        {
            return self.prepared.with_overrides(moved);
        }
        if let Some(path) = to {
            self.paths[0] = path;
        } else {
            self.paths.swap(0, 1);
        }
        let doc = moved.file();
        let snapshot = doc.edit_with_snapshot_budget(budget)?.transfer_source()?;
        let xml = snapshot.shared_xml()?;
        let mut edits = Vec::new();
        for (path, boundary) in self.paths.iter().zip(self.boundaries) {
            if path.steps().is_empty() {
                continue;
            }
            let span = snapshot.element_range(path)?;
            if !boundary.before.is_empty() {
                edits.push((span.start..span.start, boundary.before));
            }
            let n = boundary.temporary;
            if n != 0 {
                let at =
                    span.start + memchr::memrchr(b'<', &xml[span.clone()]).ok_or_else(invalid)?;
                let start = at
                    .checked_sub(n)
                    .filter(|i| *i >= span.start)
                    .ok_or_else(invalid)?;
                edits.push((start..at, Vec::new()));
                edits.push((span.end..span.end, xml[start..at].to_vec()));
            }
            if !boundary.after.is_empty() {
                edits.push((span.end..span.end, boundary.after));
            }
        }
        let after = splice(&xml, edits, budget)?;
        let result = doc.publish_parts(
            (xml, after),
            1,
            false,
            Vec::new(),
            budget,
            (None, Some(&snapshot)),
        )?;
        self.prepared.with_overrides(result)
    }

    #[inline(never)]
    pub(super) fn move_block(
        self,
        doc: &Docx,
        original: DocxEditor,
        node: &Node<'_>,
        placement: &Placement<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let file = self.prepared.file();
        let mut path;
        let moved = if let Some((pos, anchor)) = self.body {
            let mut edit = WorkEdit::from(file.edit_with_snapshot_budget(budget)?)?;
            let position = edit.move_paragraph(pos, anchor)?;
            path = ElementPath::new([ElementStep::Paragraph(position)]);
            edit.commit(file)?
        } else {
            path = ElementPath::body();
            file.move_nested(
                file.edit_with_snapshot_budget(budget)?,
                node,
                placement,
                budget,
                Some(&mut path),
            )?
        };
        // Only the native move knows whether detaching the external markers
        // left the destination at the original slot. Discard preparation in
        // that case, even if it has already changed the marker locations.
        if moved.operations() == 0 {
            return WorkEdit::from(original)?.commit(doc);
        }
        self.finish(moved, Some(path), budget)
    }
}

#[cold]
fn invalid() -> Error {
    refusal("move the entire range in Word to keep its boundaries together")
}

#[derive(Default)]
struct Marks {
    nodes: [Option<Range<usize>>; 3],
    scope: [Option<InScopeNamespaces>; 3],
    column: bool,
    duplicate: bool,
    reference_run: Option<Range<usize>>,
}

#[derive(Default)]
struct Edges {
    before: usize,
    head: usize,
    tail: usize,
    after: usize,
    following: Option<usize>,
}

#[inline(never)]
fn cut(
    source: &Snapshot,
    paths: &[ElementPath],
    boundaries: &mut [Boundary; 2],
    slot: Option<&Range<usize>>,
    budget: usize,
) -> Result<Option<Arc<Vec<u8>>>> {
    let xml = source.xml_bytes();
    let mut spans = Vec::new();
    for path in paths {
        spans.push(source.element_range(path)?);
    }
    // The preceding tag can also be an explicit closing tag of a marker.
    if !spans.iter().any(|s| {
        possible(&xml[s.clone()])
            || memchr::memrchr(b'<', &xml[..s.start]).is_some_and(|prev| {
                xml.get(prev + 1) != Some(&b'/') || possible(&xml[prev..s.start])
            })
    }) {
        return Ok(None);
    }
    let mut edges = [Edges::default(), Edges::default()];
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let word = source.word_namespace().as_bytes();
    let mut known = HashMap::<String, usize>::new();
    let mut marks = Vec::<(String, Marks)>::new();
    let mut last = 0;
    let mut run = None;
    let mut p_head = None;
    let mut prefix = 0;
    let mut reference: Option<usize> = None;
    loop {
        let offset = |n| origin.offset(n).ok_or_else(invalid);
        let at = offset(reader.buffer_position())?;
        let event = transfer::event(&mut reader)?;
        let end = offset(reader.buffer_position())?;
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::End(e) => {
                if e.local_name().as_ref() == b"r"
                    && let (Some(start), Some(id)) = (run.take(), reference.take())
                {
                    marks[id].1.reference_run = Some(start..end);
                    continue;
                }
                for (i, span) in spans.iter().enumerate() {
                    if span.end == end {
                        edges[i].tail = at;
                    }
                }
                last = end;
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        let (ns, name) = reader.resolver().resolve_element(tag.name());
        if !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == word) {
            last = end;
            run = None;
            continue;
        }
        let name = name.as_ref();
        let head = p_head.take();
        for (i, s) in spans.iter().enumerate() {
            if s.start == at {
                edges[i].before = last;
                edges[i].head = end;
            }
        }
        match name {
            b"p" if empty => {
                last = end;
                continue;
            },
            b"p" if !empty => {
                p_head = Some(end);
                for (i, s) in spans.iter().enumerate() {
                    if last == s.end && !spans.iter().any(|r| r.start == at) {
                        edges[i].following = Some(end);
                    }
                }
                continue;
            },
            b"pPr" | b"rPr" => {
                if !empty {
                    reader
                        .read_to_end(tag.name())
                        .map_err(litchi_docx::Error::from)?;
                }
                let end = offset(reader.buffer_position())?;
                if let Some(head) = head {
                    for edge in &mut edges {
                        if edge.following == Some(head) {
                            edge.following = Some(end);
                        }
                        if edge.head == head {
                            edge.head = end;
                        }
                    }
                }
                continue;
            },
            b"r" if !empty => {
                run = Some(at);
                reference = None;
                continue;
            },
            b"txbxContent" if !empty => {
                reader
                    .read_to_end(tag.name())
                    .map_err(litchi_docx::Error::from)?;
                last = offset(reader.buffer_position())?;
                continue;
            },
            _ => {},
        }
        let (family, index) = if name == b"commentReference" {
            ("comment", 2)
        } else if let Some(pair) = Snapshot::range_marker(name) {
            (pair.0, usize::from(!pair.1))
        } else {
            last = end;
            run = None;
            continue;
        };
        if let Some(next) = slot
            && next.contains(&at)
            && last <= next.start
        {
            prefix = end;
        }
        let mut id = None;
        let mut column = false;
        let mut attrs = tag.checked_attributes();
        while let Some(a) = transfer::attribute(&mut attrs)? {
            let (ns, local) = reader.resolver().resolve_attribute(a.key);
            if matches!(ns, ResolveResult::Bound(n) if n.as_ref() == word) {
                match local.as_ref() {
                    b"id" => id = Some(transfer::value(&a, &reader)?.into_owned()),
                    b"colFirst" | b"colLast" => column = true,
                    _ => {},
                }
            }
        }
        let Some(id) = id else { continue };
        let key = format!(
            "{} {id}",
            if family == "perm" {
                "permission"
            } else {
                family
            }
        );
        let slot = *known.entry(key.clone()).or_insert(marks.len());
        if slot == marks.len() {
            marks.push((key, Marks::default()));
        }
        let entry = &mut marks[slot].1;
        if index == 2 {
            if reference.is_some() {
                run = None;
            }
            reference = Some(slot);
        } else if run.is_some() {
            run = None;
        }
        // Only a marker inside a selected block, at one of its boundaries,
        // or at the paste slot can be lifted into another namespace scope.
        if index == 0 || spans.iter().any(|s| s.contains(&at) || s.end == last) || at < prefix {
            let mut bindings = in_scope_declarations(reader.resolver());
            bindings
                .retain(|(p, _)| p.is_empty() || memchr::memmem::find(tag.as_ref(), p).is_some());
            entry.scope[index] = Some(InScopeNamespaces::from_declarations(bindings));
        }
        if !empty {
            reader
                .read_to_end(tag.name())
                .map_err(litchi_docx::Error::from)?;
        }
        entry.duplicate |= entry.nodes[index]
            .replace(at..offset(reader.buffer_position())?)
            .is_some();
        entry.column |= column;
        for (i, s) in spans.iter().enumerate() {
            if last == s.end {
                edges[i].after = end;
            }
        }
    }
    let removed_comments = &mut boundaries[0].removed_comments;
    let mut moves = Vec::new();
    for (key, marks) in &marks {
        let [start, end, reference] = &marks.nodes;
        let owner = |m: &Option<Range<usize>>| {
            m.as_ref()
                .and_then(|r| spans.iter().position(|s| s.contains(&r.start)))
        };
        let (left, right) = (owner(start), owner(end));
        if left.is_some()
            && left == right
            && (!key.starts_with("comment ")
                || (removed_comments.is_none() && owner(reference) == left)
                || (removed_comments.is_some() && reference.is_none()))
        {
            continue;
        }
        let fail = || {
            Error::new(
                Code::UnsupportedCapability,
                format!(
                    "Keep {key} together. Repair its markers or move the entire range in Word."
                ),
            )
        };
        let (Some(start), Some(end)) = (start, end) else {
            if left != right {
                return Err(fail());
            }
            continue;
        };
        let whole = spans.iter().enumerate().position(|(i, s)| {
            let edge = &edges[i];
            start.start >= edge.before
                && start.start < s.end
                && end.start >= s.start
                && (end.start < s.end || end.start < edge.after)
        });
        // A control can keep both external markers around its replacement
        // paragraph. Only shorten ranges with an endpoint in the deletion.
        if left == right && (whole.is_none() || removed_comments.is_some() && left.is_none()) {
            continue;
        }
        let comment = key.starts_with("comment ");
        let shorten = key.starts_with("bookmark ") || key.starts_with("permission ") || comment;
        if removed_comments.is_some() && !shorten {
            continue;
        }
        if start.end > end.start || marks.column || marks.duplicate {
            return Err(fail());
        }
        // Word deletes a comment with its reference, even when the
        // beginning of the highlighted text survives the deletion.
        if let Some(ids) = removed_comments
            && let Some(id) = key.strip_prefix("comment ")
            && (owner(reference).is_some() || whole.is_some())
        {
            let reference = if owner(reference).is_some() {
                reference.as_ref()
            } else {
                // Never strip a neighbouring run containing more than the reference.
                marks
                    .reference_run
                    .as_ref()
                    .filter(|run| run.start >= end.end && run.start < edges[0].after)
            }
            .ok_or_else(fail)?;
            ids.push(id.parse().map_err(|_| fail())?);
            for marker in [start, end, reference] {
                moves.push((marker.clone(), Slot::Drop, Vec::new()));
            }
            continue;
        }
        if removed_comments.is_some() && whole.is_some() {
            for marker in [start, end] {
                moves.push((marker.clone(), Slot::Drop, Vec::new()));
            }
            continue;
        }
        let mut move_to = |r: &Range<usize>, destination: Slot| -> Result<()> {
            let k = if r == start {
                0
            } else if r == end {
                1
            } else {
                2
            };
            let data = marks.scope[k]
                .as_ref()
                .ok_or_else(fail)?
                .make_self_contained(&xml[r.clone()], &Default::default())
                .map_err(litchi_docx::Error::from)?
                .into_owned();
            moves.push((r.clone(), destination, data));
            Ok(())
        };
        if let Some(i) = whole {
            let edge = &edges[i];
            if !comment && left != Some(i) && right != Some(i) {
                move_to(start, Slot::Outside(i, true))?;
                move_to(end, Slot::Outside(i, false))?;
                continue;
            }
            if edge.tail == 0 {
                return Err(fail());
            }
            if left != Some(i) {
                move_to(start, Slot::At(edge.head))?;
            }
            if right != Some(i) {
                move_to(
                    end,
                    if comment {
                        Slot::At(edge.tail)
                    } else {
                        Slot::Tail(i, edge.tail)
                    },
                )?;
            }
            if comment && owner(reference) != Some(i) {
                let run = marks
                    .reference_run
                    .as_ref()
                    .filter(|r| r.start >= end.end && r.start < edge.after)
                    .ok_or_else(fail)?;
                move_to(run, Slot::At(edge.tail))?;
            }
        } else if removed_comments.is_some() {
            if left.is_some() {
                move_to(start, Slot::At(edges[0].following.unwrap_or(spans[0].end)))?;
            } else {
                // The preceding paragraph mark is still part of the range.
                move_to(end, Slot::At(spans[0].start))?;
            }
        } else if comment && (reference.is_none() || owner(reference) != right) {
            return Err(fail());
        } else if comment && right.is_some() {
            move_to(start, Slot::At(end.start))?;
        } else if shorten {
            if !comment
                && let Some(slot) = slot
                && left.is_some()
                && right.is_none()
                && (slot.start..prefix).contains(&end.start)
            {
                // A pasted block at the right edge stays outside the range.
                move_to(end, Slot::At(slot.start))?;
            }
            for (marker, side) in [(start, left), (end, right)] {
                if let Some(i) = side {
                    let at = if marker == end && paths.len() == 2 {
                        spans[i].start
                    } else {
                        edges[i].following.unwrap_or(if marker == start {
                            spans[i].end
                        } else {
                            spans[i].start
                        })
                    };
                    move_to(marker, Slot::At(at))?;
                }
            }
        } else {
            return Err(fail());
        }
    }
    if moves.is_empty() {
        return Ok(None);
    }
    let mut order: Vec<(usize, usize)> = moves
        .iter()
        .enumerate()
        .map(|(i, (r, destination, _))| {
            (
                if matches!(destination, Slot::Tail(..)) {
                    xml.len() + r.start
                } else {
                    r.start
                },
                i,
            )
        })
        .collect();
    order.sort_unstable();
    let mut edits = Vec::with_capacity(moves.len() * 2);
    for (_, i) in order {
        let (range, destination, data) = &mut moves[i];
        edits.push((range.clone(), Vec::new()));
        match *destination {
            Slot::Drop => {},
            Slot::Outside(k, true) => boundaries[k].before.append(data),
            Slot::Outside(k, false) => boundaries[k].after.append(data),
            Slot::Tail(k, at) => {
                boundaries[k].temporary += data.len();
                edits.push((at..at, std::mem::take(data)));
            },
            Slot::At(at) => edits.push((at..at, std::mem::take(data))),
        }
    }
    splice(xml, edits, budget).map(Some)
}

// Use the same marker placement as a cut within the body. A whole pair
// outside the block travels in its own namespace scope.
pub(super) fn story_block(
    source: &Snapshot,
    path: &ElementPath,
    budget: usize,
) -> Result<(Snapshot, Boundary)> {
    let mut boundaries = Default::default();
    let prepared = if possible(source.xml_bytes())
        && let Some(after) = cut(
            source,
            std::slice::from_ref(path),
            &mut boundaries,
            None,
            budget,
        )? {
        litchi_docx::document::raw::Tree::from_xml(Arc::unwrap_or_clone(after), Default::default())?
            .source()
            .clone()
    } else {
        source.clone()
    };
    let [boundary, _] = boundaries;
    Ok((prepared, boundary))
}

impl Boundary {
    pub(super) fn enclose(mut self, mut block: Vec<u8>) -> Result<Vec<u8>> {
        if self.temporary > 0 {
            let at = memchr::memrchr(b'<', &block).ok_or_else(invalid)?;
            let start = at.checked_sub(self.temporary).ok_or_else(invalid)?;
            let mut end = block.split_off(at);
            let mut markers = block.split_off(start);
            block.append(&mut end);
            block.append(&mut markers);
        }
        if self.before.is_empty() && self.after.is_empty() {
            return Ok(block);
        }
        self.before.append(&mut block);
        self.before.append(&mut self.after);
        Ok(self.before)
    }
}
