//! Resolve text placement against the same navigation snapshot as the source.
use super::{
    Change, Item, Kind, Nav, Node, Odp, Placement, Position, Result, SemanticLimits, WriteCommit,
    out_of_range, unsupported_target,
};
use litchi_odp::scene::{TextAction, TextPosition};

fn position(node: &Node<'_>) -> Result<TextPosition> {
    let (story, paragraph, index) = match node.item() {
        Item::Paragraph(s, i) => (s, None, *i),
        Item::Run(s, p, i) => (s, Some(*p), *i),
        _ => return Err(unsupported_target("choose an ODP paragraph or run")),
    };
    Ok(TextPosition {
        story: story.clone(),
        paragraph,
        index,
    })
}

fn parent(node: &Node<'_>, run: bool) -> Result<TextPosition> {
    let (story, paragraph) = match node.item() {
        Item::Paragraph(story, p) if run => (story.clone(), Some(*p)),
        Item::Object(_, Kind::Shape) | Item::Notes(_) | Item::Cell(..) if !run => (
            node.own_story()
                .ok_or_else(|| unsupported_target("choose a shape with a text story"))?,
            None,
        ),
        _ => {
            return Err(unsupported_target(
                "place a run in a paragraph or a paragraph in a text story",
            ));
        },
    };
    Ok(TextPosition {
        story,
        paragraph,
        index: 0,
    })
}

fn siblings(a: &TextPosition, b: &TextPosition) -> bool {
    a.story == b.story && a.paragraph == b.paragraph
}

/// A move uses a final index. Before and after refer to the original elements.
fn destination(
    file: &Odp,
    source: &TextPosition,
    parent: Option<&Node<'_>>,
    place: &Placement<'_>,
) -> Result<TextPosition> {
    let nav = Nav::new(file);
    let run = source.paragraph.is_some();
    let mut target = if let Some(p) = parent {
        self::parent(p, run)?
    } else {
        source.clone()
    };
    let anchor = match place {
        Placement::Before(path) | Placement::After(path) => {
            let at = position(&crate::path::resolve::get(&nav, path)?)?;
            if run != at.paragraph.is_some() || parent.is_some() && !siblings(&target, &at) {
                return Err(unsupported_target(
                    "choose a sibling of the new ODP text element",
                ));
            }
            target = at;
            Some(target.index + usize::from(matches!(place, Placement::After(_))))
        },
        Placement::Into(path, _) => {
            let dest = self::parent(&crate::path::resolve::get(&nav, path)?, run)?;
            if parent.is_some() && !siblings(&dest, &target) {
                return Err(unsupported_target(
                    "the insertion names two different ODP parents",
                ));
            }
            target = dest;
            None
        },
        _ => None,
    };
    let story = file
        .scene()?
        .story(&target.story)
        .ok_or_else(|| unsupported_target("choose an ODP text story"))?;
    let count = target.paragraph.map_or_else(
        || story.paragraphs().len(),
        |p| story.paragraphs()[p].runs().len(),
    );
    let moving = parent.is_none() && siblings(source, &target);
    let end = count - usize::from(moving);
    target.index = match place {
        Placement::Start => 0,
        Placement::Position(p) | Placement::Into(_, Some(p)) => p.get(),
        _ => anchor.map_or(end, |i| i - usize::from(moving && source.index < i)),
    };
    if target.index > end {
        return Err(out_of_range("the text position is outside its parent"));
    }
    Ok(target)
}

pub(super) fn move_text(node: &Node<'_>, placement: &Placement<'_>) -> Result<Change> {
    let from = position(node)?;
    let to = destination(node.file(), &from, None, placement)?;
    Ok(Change::TransferText {
        from,
        to,
        action: if matches!(placement, Placement::Before(_)) {
            TextAction::MoveBefore
        } else {
            TextAction::Move
        },
    })
}

pub(super) fn swap(left: &Node<'_>, right: &Node<'_>) -> Result<Change> {
    Ok(Change::TransferText {
        from: position(left)?,
        to: position(right)?,
        action: TextAction::Swap,
    })
}

pub(super) fn copy(
    parent: &Node<'_>,
    path: &str,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let file = parent.file();
    let source = crate::path::resolve::get(&Nav::new(file), &crate::path::PathArg::parse(path)?)?;
    let from = position(&source)?;
    let place = node.placement().unwrap_or(&Placement::End);
    let to = destination(file, &from, Some(parent), place)?;
    let action = if matches!(place, Placement::Before(_)) {
        TextAction::CopyBefore
    } else {
        TextAction::Copy
    };
    let index = to.index;
    let kind = source.element();
    let mut plan = if node.props().is_empty() {
        super::Plan::default()
    } else {
        super::plan_set(std::slice::from_ref(&source), node.props(), limits, false)?
    };
    // Style and text overrides apply to the copy, including when it
    // precedes the source. A no-op override still leaves the insertion.
    if !plan.removals.is_empty()
        && from.paragraph.is_none()
        && source
            .scene()
            .story(&from.story)
            .is_some_and(|s| s.paragraphs()[from.index].has_inline_objects())
    {
        let key = node
            .props()
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("text"))
            .map_or("text", |(k, _)| k.as_str());
        return Err(super::add_property(
            key,
            "Copy the paragraph first, then replace the inline object on the copy.",
        ));
    }
    plan.cell_text.append(&mut plan.changes);
    for change in &mut plan.cell_text {
        let (story, p, r) = match change {
            Change::SetParagraphText {
                story, paragraph, ..
            }
            | Change::ReplaceInline {
                story,
                paragraph: Some(paragraph),
                ..
            }
            | Change::FormatInline {
                story,
                paragraph: Some(paragraph),
                ..
            } => (story, paragraph, None),
            Change::SetRunText {
                story,
                paragraph,
                run,
                ..
            } => (story, paragraph, Some(run)),
            Change::SetTextProperties {
                story,
                paragraph,
                run,
                ..
            } => (story, paragraph, run.as_mut()),
            _ => {
                return Err(unsupported_target(
                    "set this property after copying the text",
                ));
            },
        };
        *story = to.story.clone();
        *p = to.paragraph.unwrap_or(index);
        if let (Some(_), Some(r)) = (to.paragraph, r) {
            *r = index;
        }
    }
    let copy = Change::TransferText { from, to, action };
    let commit = super::commit_scene(file, &[copy], &plan.cell_text, limits)?;
    let mut steps = parent.steps().to_vec();
    steps.push(crate::node::PathStep::at(kind.name(), Position::new(index)));
    Ok((commit, super::owned_path(&steps)))
}

// A copy with overrides has three successive layouts in the same edit.
// Apply the new text to the copy before resolving its remaining runs.
pub(super) fn before_format(change: &Change, first: &[Change]) -> bool {
    matches!(
        change,
        Change::InsertParagraph { .. }
            | Change::InsertParagraphBefore { .. }
            | Change::SetStoryText { .. }
            | Change::SetParagraphText { .. }
            | Change::ReplaceInline { .. }
    ) || matches!(first, [Change::TransferText { .. }])
        && matches!(change, Change::SetRunText { .. })
}
