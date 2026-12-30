//! Word leaves partial bookmarks and permissions at the cut site. A
//! comment cut with its reference becomes a point comment at that end.
use super::super::{
    element::{refusal, structural_path},
    main_part::splice,
    write::Commit,
};
use super::{
    Docx, PathArg, Placement, Result, Selection, WorkEdit, body_insertion_limit, move_anchor,
    resolve_path,
};
use crate::{Code, Error};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::document::{ElementPath, Error as Leaf, Refusal, Snapshot};
use litchi_ooxml_common::{
    mce::InScopeNamespaces, private::in_scope_declarations, xml::attributes::BytesStartExt as _,
};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use std::{collections::HashMap, ops::Range, sync::Arc};

pub(super) fn partial(error: &Error) -> bool {
    matches!(
        error.leaf(),
        crate::error::Source::DocxTransaction(Leaf::Refused {
            reason: Refusal::OpenRange,
            ..
        })
    )
}

impl Docx {
    #[inline(never)]
    pub(super) fn move_cut(
        &self,
        path: PathArg<'_>,
        placement: Placement<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let cut = self.cut_boundaries(&path, None, budget)?;
        // A marker left between paragraphs occupies a physical body slot.
        // Resolve the destination against the original body before that shift.
        let node = resolve_path(self, &path)?;
        let moved = if let Ok(Selection::Paragraph(pos)) = Selection::from_node(&node)
            && let Ok(anchor) = move_anchor(self, &node, pos, &placement)
            && let Some(block) = node.block()?
        {
            let from = block.position().get();
            let unchanged = match &placement {
                Placement::Start => from == 0,
                Placement::Position(at) | Placement::Into(_, Some(at)) => at.get() == from,
                Placement::Before(p) | Placement::After(p) => {
                    let after = usize::from(matches!(placement, Placement::After(_)));
                    resolve_path(self, p)?
                        .block()?
                        .is_some_and(|b| (from..=from + 1).contains(&(b.position().get() + after)))
                },
                Placement::End | Placement::Into(_, None) => {
                    body_insertion_limit(&super::super::nav::load_body(self)?) == from + 1
                },
            };
            if unchanged {
                return WorkEdit::from(self.edit_with_snapshot_budget(budget)?)?.commit(self);
            }
            let mut edit = WorkEdit::from(cut.file().edit_with_snapshot_budget(budget)?)?;
            edit.move_paragraph(pos, anchor)?;
            edit.commit(cut.file())?
        } else {
            cut.file().move_inner(path, placement, budget)?
        };
        cut.with_overrides(moved)
    }

    pub(super) fn cut_boundaries(
        &self,
        a: &PathArg<'_>,
        b: Option<&PathArg<'_>>,
        budget: usize,
    ) -> Result<Commit> {
        let path = |p| structural_path(&resolve_path(self, p)?);
        let first = path(a)?;
        let second = b.map(path).transpose()?;
        let editor = self.edit_with_snapshot_budget(budget)?;
        self.change_main(editor, budget, 1, |xml, _, source, _| {
            cut(source, &first, second.as_ref(), xml, budget)
        })
    }
}

#[inline(never)]
fn cut(
    source: &Snapshot,
    first: &ElementPath,
    second: Option<&ElementPath>,
    xml: &[u8],
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let mut spans = vec![source.element_range(first)?];
    if let Some(second) = second {
        spans.push(source.element_range(second)?);
    }
    let mut moves = Vec::new();
    let mut following = [None; 2];
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let word = source.word_namespace().as_bytes();
    // Kept in document order, so that nothing has to be sorted by position.
    let mut marks = Vec::<((&str, String), Marks)>::new();
    let mut known = HashMap::<String, usize>::new();
    let mut boxes = 0;
    let mut previous_tag_end = None;
    loop {
        let offset = |n| {
            origin
                .offset(n)
                .ok_or_else(|| refusal("invalid range marker offset"))
        };
        let at = offset(reader.buffer_position())?;
        let event = reader.read_event().map_err(litchi_docx::Error::from)?;
        let previous = previous_tag_end;
        if matches!(event, Event::Start(_) | Event::Empty(_) | Event::End(_)) {
            previous_tag_end = Some(offset(reader.buffer_position())?);
        }
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::End(e) if e.local_name().as_ref() == b"txbxContent" => {
                boxes -= 1;
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        let (ns, name) = reader.resolver().resolve_element(tag.name());
        if !empty && name.as_ref() == b"txbxContent" {
            boxes += 1;
        }
        if boxes != 0 || !matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == word) {
            continue;
        }
        // Word anchors a cut boundary at the first surviving character.
        // Keep it inside the next paragraph when there is one, so that
        // subsequent body indices still address the same blocks.
        let adjacent = |end| Some(end) == previous;
        if name.as_ref() == b"p" && !empty && !spans.iter().any(|s| s.contains(&at)) {
            if let Some(i) = spans.iter().position(|s| adjacent(s.end)) {
                following[i] = Some(offset(reader.buffer_position())?);
            }
            continue;
        }
        if name.as_ref() == b"pPr"
            && let Some(slot) = following.iter_mut().find(|s| s.is_some_and(adjacent))
        {
            if !empty {
                reader
                    .read_to_end(tag.name())
                    .map_err(litchi_docx::Error::from)?;
            }
            *slot = Some(offset(reader.buffer_position())?);
            continue;
        }
        let (family, index) = match name.as_ref() {
            b"bookmarkStart" => ("bookmark", 0),
            b"bookmarkEnd" => ("bookmark", 1),
            b"permStart" => ("permission", 0),
            b"permEnd" => ("permission", 1),
            b"commentRangeStart" => ("comment", 0),
            b"commentRangeEnd" => ("comment", 1),
            b"commentReference" => ("comment", 2),
            _ => continue,
        };
        let mut id = None;
        let mut column = false;
        for attr in tag.checked_attributes() {
            let a = attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
            let (ns, local) = reader.resolver().resolve_attribute(a.key);
            if matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == word) {
                match local.as_ref() {
                    b"id" => {
                        id = Some(
                            a.decoded_and_normalized_value(
                                quick_xml::XmlVersion::Explicit1_0,
                                reader.decoder(),
                            )
                            .map_err(litchi_docx::Error::from)?
                            .into_owned(),
                        )
                    },
                    b"colFirst" | b"colLast" => column = true,
                    _ => {},
                }
            }
        }
        let Some(id) = id else { continue };
        let index_of = *known.entry(format!("{family} {id}")).or_insert(marks.len());
        if index_of == marks.len() {
            marks.push(((family, id), Marks::default()));
        }
        let entry = &mut marks[index_of].1;
        if index != 2
            && (spans.iter().any(|span| span.contains(&at)) || (family == "comment" && index == 0))
        {
            // Only bindings used by the marker can change at the cut.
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
        entry.column |= column;
        entry.duplicate |= entry.nodes[index]
            .replace(at..offset(reader.buffer_position())?)
            .is_some();
    }
    for ((family, id), marks) in marks {
        let [start, end, reference] = &marks.nodes;
        let owner = |m: &Option<Range<usize>>| {
            m.as_ref()
                .and_then(|r| spans.iter().position(|s| s.contains(&r.start)))
        };
        let (left, right) = (owner(start), owner(end));
        if left == right {
            continue;
        }
        let invalid = || {
            Error::new(
                Code::UnsupportedCapability,
                format!(
                    "Keep {family} {id} together. Repair its markers or move the entire range in Word."
                ),
            )
        };
        let (Some(start), Some(end)) = (start, end) else {
            return Err(invalid());
        };
        if start.end > end.start
            || marks.column
            || marks.duplicate
            || (family == "comment" && (reference.is_none() || owner(reference) != right))
        {
            return Err(invalid());
        }
        for (marker, side) in [(start, left), (end, right)] {
            let at = if family == "comment" && right.is_some() {
                if marker == end {
                    continue;
                }
                end.start
            } else if let Some(n) = side {
                following[n].unwrap_or(if marker == start {
                    spans[n].end
                } else {
                    spans[n].start
                })
            } else {
                continue;
            };
            let data = marks.scope[usize::from(marker == end)]
                .as_ref()
                .ok_or_else(invalid)?
                .make_self_contained(&xml[marker.clone()], &Default::default())
                .map_err(litchi_docx::Error::from)?
                .into_owned();
            moves.push((marker.clone(), at, data));
        }
    }
    if moves.is_empty() {
        return Err(refusal(
            "move the entire tracked range or complex field in Word",
        ));
    }
    let mut order: Vec<(usize, usize)> = (moves.iter().enumerate())
        .map(|(i, (range, _, _)): (usize, &(Range<usize>, usize, Vec<u8>))| (range.start, i))
        .collect();
    order.sort_unstable();
    let mut edits = Vec::with_capacity(moves.len() * 2);
    for (_, i) in order {
        let (range, at, data) = &mut moves[i];
        edits.push((range.clone(), Vec::new()));
        edits.push((*at..*at, std::mem::take(data)));
    }
    splice(xml, edits, budget)
}

#[derive(Default)]
struct Marks {
    nodes: [Option<Range<usize>>; 3],
    scope: [Option<InScopeNamespaces>; 2],
    column: bool,
    duplicate: bool,
}
