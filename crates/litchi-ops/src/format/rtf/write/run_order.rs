//! Resolve sibling placements against the original paragraph.

use super::{
    Code, Commit, Error, FileFormat, LimitKind, Node, Placement, Position, Result, Rtf,
    SemanticLimits, bound, native_edit, publish_format, run_add_position, run_sibling_position,
};

pub(super) enum Destination<'a, 'b> {
    Move(&'a Placement<'b>),
    Swap(Node<'a>),
}

pub(super) fn reorder(
    file: &Rtf,
    left: Node<'_>,
    from: Position,
    dest: Destination<'_, '_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let paragraph = left
        .paragraph_position()
        .ok_or_else(|| Error::new(Code::UnsupportedType, "choose a body run"))?;
    let first = from.get();
    let mut bytes = left.native_run().map_or(0, |r| r.text().len());
    let edit = native_edit(file, limits)?;
    let end = matches!(
        dest,
        Destination::Move(Placement::End | Placement::Into(_, None))
    );
    let (to, swap) = match dest {
        Destination::Swap(right) => {
            bytes += right.native_run().map_or(0, |r| r.text().len());
            (run_sibling_position(right, paragraph)?, true)
        },
        Destination::Move(place) => {
            let count = file
                .package()
                .body()
                .paragraphs()
                .nth(paragraph.get())
                .ok_or_else(|| Error::new(Code::PathNotFound, "missing RTF paragraph"))?
                .runs()
                .count();
            let slot = run_add_position(file, paragraph, count, Some(place))?;
            let index = match place {
                Placement::Before(_) | Placement::After(_) => slot - usize::from(first < slot),
                Placement::End | Placement::Into(_, None) => count.saturating_sub(1),
                _ => slot,
            };
            if index >= count {
                return Err(Error::new(
                    Code::OutOfRange,
                    "choose an existing run index in this paragraph",
                )
                .with_format(FileFormat::Rtf));
            }
            (index, false)
        },
    };
    bound(
        LimitKind::ExpandedTargets,
        if swap && first != to { 2 } else { 1 },
        limits.max_expanded_targets(),
    )?;
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    let native = if swap {
        edit.commit_run_swap(paragraph, from, Position::new(to))
    } else if end {
        edit.commit_run_move_to_end(paragraph, from)
    } else {
        edit.commit_run_move(paragraph, from, Position::new(to))
    }?;
    publish_format(file, native, limits)
}
