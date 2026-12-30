//! A partial range stays at the cut. Paired markers immediately outside
//! a block enclose the block, including the paragraph mark after its text.
use super::super::{
    Docx, DocxEditor, Kind, Node,
    element::{element_path, refusal},
    main_part::splice,
    write::{Commit, WorkEdit},
};
use super::{Placement, Result, Selection, body_insertion_limit, move_anchor, resolve_path};
use crate::{Code, Error};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::document::{BodyAnchor, BodyBlock, ElementPath, ElementStep, Snapshot};
use litchi_ooxml_common::{
    mce::InScopeNamespaces, private::in_scope_declarations, xml::attributes::BytesStartExt as _,
};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use std::{collections::HashMap, ops::Range, sync::Arc};

fn possible(xml: &[u8]) -> bool {
    [b"Start".as_slice(), b"End", b"commentReference"]
        .iter()
        .any(|name| memchr::memmem::find(xml, name).is_some())
}

pub(super) struct Cut {
    pub(super) prepared: Commit,
    paths: [ElementPath; 2],
    before: Option<BodyAnchor>,
    tails: [usize; 2],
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
        let source = match editor {
            DocxEditor::Source(e) => e.source()?,
            DocxEditor::Edit(e) => e.source()?,
            DocxEditor::Unsigned(p) => p.edit()?.source()?,
        };
        if !possible(source.xml_bytes()) {
            return Ok(None);
        }
        let paths = [
            element_path(first)?,
            second.map(element_path).transpose()?.unwrap_or_default(),
        ];
        let slot = if let Some(placement) = placement
            && let Ok(Selection::Paragraph(pos)) = Selection::from_node(first)
            && let Ok(anchor) = move_anchor(doc, first, pos, placement)
        {
            source.paste_boundary(anchor)?
        } else {
            None
        };
        let mut tails = [0; 2];
        let Some(after) = cut(
            &source,
            &paths[..1 + usize::from(second.is_some())],
            &mut tails,
            slot.as_ref().map(|(range, _)| range),
            budget,
        )?
        else {
            return Ok(None);
        };
        doc.edit_policy()?;
        let prepared = doc.publish_parts(
            (source.shared_xml()?, after),
            1,
            false,
            Vec::new(),
            budget,
            None,
        )?;
        Ok(Some(Self {
            prepared,
            paths,
            tails,
            before: slot.map(|(_, p)| BodyAnchor::Before(BodyBlock::Paragraph(p))),
        }))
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
        if self.tails == [0, 0] {
            return self.prepared.with_overrides(moved);
        }
        if let Some(path) = to {
            self.paths[0] = path;
        } else {
            self.paths.swap(0, 1);
        }
        let doc = moved.file();
        let result = doc.change_main(
            doc.edit_with_snapshot_budget(budget)?,
            budget,
            1,
            |xml, _, snapshot, _| {
                let mut edits = Vec::new();
                for (path, n) in self.paths.iter().zip(self.tails) {
                    if n == 0 {
                        continue;
                    }
                    let span = snapshot.element_range(path)?;
                    let at = span.start
                        + memchr::memrchr(b'<', &xml[span.clone()]).ok_or_else(invalid)?;
                    let start = at
                        .checked_sub(n)
                        .filter(|i| *i >= span.start)
                        .ok_or_else(invalid)?;
                    edits.push((start..at, Vec::new()));
                    edits.push((span.end..span.end, xml[start..at].to_vec()));
                }
                splice(xml, edits, budget)
            },
        )?;
        self.prepared.with_overrides(result)
    }

    pub(super) fn move_block(
        self,
        doc: &Docx,
        node: &Node<'_>,
        placement: &Placement<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let file = self.prepared.file();
        let mut path;
        let moved = if let Ok(Selection::Paragraph(pos)) = Selection::from_node(node)
            && let Ok(anchor) = move_anchor(doc, node, pos, placement)
            && let Some(block) = node.block()?
        {
            let from = block.position().get();
            let unchanged = match placement {
                Placement::Start => from == 0,
                Placement::Position(at) | Placement::Into(_, Some(at)) => at.get() == from,
                Placement::Before(p) | Placement::After(p) => {
                    let after = usize::from(matches!(placement, Placement::After(_)));
                    resolve_path(doc, p)?
                        .block()?
                        .is_some_and(|b| (from..=from + 1).contains(&(b.position().get() + after)))
                },
                Placement::End | Placement::Into(_, None) => {
                    body_insertion_limit(&super::super::nav::load_body(doc)?) == from + 1
                },
            };
            if unchanged {
                return WorkEdit::from(doc.edit_with_snapshot_budget(budget)?)?.commit(doc);
            }
            let mut edit = WorkEdit::from(file.edit_with_snapshot_budget(budget)?)?;
            let position = edit.move_paragraph(pos, self.before.unwrap_or(anchor))?;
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
        self.finish(moved, Some(path), budget)
    }
}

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
    tails: &mut [usize; 2],
    slot: Option<&Range<usize>>,
    budget: usize,
) -> Result<Option<Arc<Vec<u8>>>> {
    let xml = source.xml_bytes();
    let mut spans = Vec::new();
    for path in paths {
        spans.push(source.element_range(path)?);
    }
    // Two boundary markers can both sit outside a paragraph. A preceding
    // closing tag rules out this form even on a document rich in bookmarks.
    if !spans.iter().any(|s| {
        possible(&xml[s.clone()])
            || memchr::memrchr(b'<', &xml[..s.start])
                .is_some_and(|prev| xml.get(prev + 1) != Some(&b'/'))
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
        let event = reader.read_event().map_err(litchi_docx::Error::from)?;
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
        for attr in tag.checked_attributes() {
            let a = attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
            let (ns, local) = reader.resolver().resolve_attribute(a.key);
            if matches!(ns, ResolveResult::Bound(n) if n.as_ref() == word) {
                match local.as_ref() {
                    b"id" => {
                        id = Some(
                            a.decoded_and_normalized_value(
                                quick_xml::XmlVersion::Explicit1_0,
                                reader.decoder(),
                            )
                            .map_err(litchi_docx::Error::from)?,
                        )
                    },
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
    let mut moves = Vec::new();
    for (key, marks) in marks {
        let [start, end, reference] = &marks.nodes;
        let owner = |m: &Option<Range<usize>>| {
            m.as_ref()
                .and_then(|r| spans.iter().position(|s| s.contains(&r.start)))
        };
        let (left, right) = (owner(start), owner(end));
        if left.is_some()
            && left == right
            && (!key.starts_with("comment ") || owner(reference) == left)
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
        if left == right && whole.is_none() {
            continue;
        }
        if start.end > end.start || marks.column || marks.duplicate {
            return Err(fail());
        }
        let comment = key.starts_with("comment ");
        let mut move_to = |r: &Range<usize>, at: usize, tail: Option<usize>| -> Result<()> {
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
            if let Some(i) = tail {
                tails[i] += data.len();
            }
            moves.push((r.clone(), at, data, tail.is_some()));
            Ok(())
        };
        if let Some(i) = whole {
            let edge = &edges[i];
            if edge.tail == 0 {
                if left == right {
                    continue;
                }
                return Err(fail());
            }
            if left != Some(i) {
                move_to(start, edge.head, None)?;
            }
            if right != Some(i) {
                move_to(end, edge.tail, (!comment).then_some(i))?;
            }
            if comment && owner(reference) != Some(i) {
                let run = marks
                    .reference_run
                    .as_ref()
                    .filter(|r| r.start >= end.end && r.start < edge.after)
                    .ok_or_else(fail)?;
                move_to(run, edge.tail, None)?;
            }
        } else if comment && (reference.is_none() || owner(reference) != right) {
            return Err(fail());
        } else if comment && right.is_some() {
            move_to(start, end.start, None)?;
        } else if key.starts_with("bookmark ") || key.starts_with("permission ") || comment {
            if !comment
                && let Some(slot) = slot
                && left.is_some()
                && right.is_none()
                && (slot.start..prefix).contains(&end.start)
            {
                // A pasted block at the right edge stays outside the range.
                move_to(end, slot.start, None)?;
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
                    move_to(marker, at, None)?;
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
        .map(|(i, (r, _, _, tail))| (if *tail { xml.len() + r.start } else { r.start }, i))
        .collect();
    order.sort_unstable();
    let mut edits = Vec::with_capacity(moves.len() * 2);
    for (_, i) in order {
        let (range, at, data, _) = &mut moves[i];
        edits.push((range.clone(), Vec::new()));
        edits.push((*at..*at, std::mem::take(data)));
    }
    splice(xml, edits, budget).map(Some)
}
