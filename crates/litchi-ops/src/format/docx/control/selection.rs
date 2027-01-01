//! An add selects either one existing run or one literal match. The story
//! splitter preserves the original run properties on both sides of the match.

use super::super::{element::structural_path, main_part::splice, write::WorkEdit};
use super::{Change, Kind, Node, NodeKind, refusal, unsupported};
use crate::{Code, Error, Result, find::Matcher};
use litchi_core::Position;
use litchi_docx::document::{Snapshot, substitute::Replacement};
use std::sync::Arc;

pub(super) fn wrap(
    target: &Node<'_>,
    source: &Snapshot,
    edit: &WorkEdit,
    changes: &[Change],
    kind: Kind,
    mut fragment: Vec<u8>,
    budget: usize,
) -> Result<(Arc<Vec<u8>>, Position)> {
    let change = |index| changes.iter().find(|c| c.index == index);
    let find = change(super::FIND);
    let path = structural_path(target)?;
    if target.kind == NodeKind::Run
        && path
            .steps()
            .iter()
            .any(|step| matches!(step, litchi_docx::document::ElementStep::Hyperlink(_)))
    {
        return Err(refusal(
            "select a direct paragraph run outside the hyperlink",
        ));
    }
    let scope = std::slice::from_ref(&path);
    let story = match edit {
        WorkEdit::Eager(e) => e.story_within(scope)?,
        WorkEdit::Source(e) => e.story_within(scope)?,
    };
    let [paragraph] = story.paragraphs() else {
        return Err(refusal("select text in one paragraph"));
    };
    let block = || {
        let reason = "choose plain text outside fields, controls, objects, revisions and links";
        match find {
            Some(f) => unsupported(reason).with_property_wire(&*f.wire),
            None => refusal(reason),
        }
    };
    let selected = if let Some(f) = find {
        let matcher = Matcher::new(&f.token, true, false);
        let mut hits = matcher.find_iter(paragraph.text());
        let hit = hits.next().ok_or_else(|| {
            Error::new(Code::NotFound, "the paragraph has no such text")
                .with_property_wire(&*f.wire)
        })?;
        if hits.next().is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "choose a unique match or select one run",
            )
            .with_property_wire(&*f.wire));
        }
        hit
    } else {
        let mut segments = paragraph.segments().filter(|s| s.is_scoped());
        let first = segments.next().ok_or_else(block)?.range();
        first.start..segments.last().map_or(first.end, |s| s.range().end)
    };
    let mut group = None;
    if !paragraph.is_text(selected.clone())
        || paragraph.segments().any(|segment| {
            let range = segment.range();
            range.start < selected.end
                && selected.start < range.end
                && *group.get_or_insert(segment.group()) != segment.group()
        })
    {
        return Err(block());
    }
    let original = &paragraph.text()[selected.clone()];
    if kind != Kind::Checkbox
        && let Some(text) = change(super::TEXT)
        && text.token != original
    {
        return Err(
            unsupported("omit text to keep the selection's displayed value")
                .with_property_wire(&*text.wire),
        );
    }
    let end = b"/></w:sdt>";
    if !fragment.ends_with(end) {
        return Err(Error::new(
            Code::InternalError,
            "missing empty control content",
        ));
    }
    fragment.truncate(fragment.len() - end.len());
    fragment.push(b'>');
    let mut replacements = Vec::new();
    let mut rest = selected;
    if kind == Kind::Checkbox {
        let checked = change(super::CHECKED).is_some_and(|c| c.token == "true");
        let glyph = if checked { "☒" } else { "☐" };
        let mut marks = original.match_indices(['☐', '☒']);
        if let Some((at, old)) = marks.next() {
            if marks.next().is_some() {
                return Err(unsupported("select just one checkbox symbol and its label")
                    .with_property_wire(&*change(super::TYPE).ok_or_else(block)?.wire));
            }
            // Word can toggle a symbol at the beginning of its own run.
            let start = rest.start + at;
            if rest.start != start {
                replacements.push(Replacement::keep(0, rest.start..start));
            }
            rest.start = start + old.len();
            replacements.push(Replacement::new(0, start..rest.start, glyph));
        } else {
            // A selected label stays in its original runs beside the glyph.
            fragment.extend_from_slice(br#"<w:r><w:t xml:space="preserve">"#);
            fragment.extend_from_slice(glyph.as_bytes());
            fragment.extend_from_slice(b" </w:t></w:r>");
        }
    }
    if !rest.is_empty() {
        replacements.push(Replacement::keep(0, rest));
    }
    let count = paragraph
        .segments()
        .map(|s| {
            replacements
                .iter()
                .filter(|r| s.range().start < r.range().end && r.range().start < s.range().end)
                .count()
        })
        .sum::<usize>();
    let mut index = 0;
    let edits: Vec<_> = story
        .replacement_splices(&replacements, &mut |_| {}, &mut |_, _, new, out| {
            if index == 0 {
                out.extend_from_slice(&fragment);
            }
            out.extend_from_slice(new);
            index += 1;
            if index == count {
                out.extend_from_slice(b"</w:sdtContent></w:sdt>");
            }
            Ok(())
        })?
        .collect();
    if index != count || count == 0 {
        return Err(block());
    }
    let paragraph = if target.kind == NodeKind::Run {
        path.split_last().ok_or_else(block)?.0
    } else {
        path
    };
    let position = source
        .inline_control_position(&paragraph, &edits)
        .map_err(|e| {
            let e = Error::from(e);
            if e.code() == Code::UnsupportedCapability {
                block()
            } else {
                e
            }
        })?;
    Ok((splice(source.xml_bytes(), edits, budget)?, position))
}
