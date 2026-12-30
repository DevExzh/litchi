//! Resolve both endpoints against the original body before detaching a run.

use super::{
    Code, Commit, Error, LimitKind, Node, Placement, Position, Result, Rtf, SemanticLimits, bound,
    native_edit, paragraph_position, publish_format, resolve_exact,
};
use litchi_rtf::edit::RunDestination as To;

pub(super) enum Destination<'a, 'b> {
    Move(&'a Placement<'b>),
    Swap(Node<'a>),
}

fn body_run(node: Node<'_>) -> Result<(Position, Position)> {
    node.paragraph_position()
        .zip(node.run_position())
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedType,
                "choose a body run for the RTF run placement",
            )
            .with_format(litchi_core::FileFormat::Rtf)
        })
}

pub(super) fn reorder(
    file: &Rtf,
    left: Node<'_>,
    from: Position,
    dest: Destination<'_, '_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let (paragraph, _) = body_run(left)?;
    let mut bytes = left.native_run().map_or(0, |r| r.text().len());
    let mut targets = 1;
    let (target, place) = match dest {
        Destination::Swap(right) => {
            let (target, run) = body_run(right)?;
            targets += usize::from((paragraph, from) != (target, run));
            bytes += right.native_run().map_or(0, |r| r.text().len());
            (target, To::Swap(run))
        },
        Destination::Move(place) => match place {
            Placement::Into(path, slot) => {
                let parent = paragraph_position(resolve_exact(file, path)?)?;
                (Position::new(parent), slot.map_or(To::End, To::At))
            },
            Placement::Before(path) | Placement::After(path) => {
                let (target, run) = body_run(resolve_exact(file, path)?)?;
                (
                    target,
                    if matches!(place, Placement::After(_)) {
                        To::After(run)
                    } else {
                        To::Before(run)
                    },
                )
            },
            Placement::End => (paragraph, To::End),
            Placement::Start => (paragraph, To::At(Position::new(0))),
            Placement::Position(slot) => (paragraph, To::At(*slot)),
        },
    };
    bound(
        LimitKind::ExpandedTargets,
        targets,
        limits.max_expanded_targets(),
    )?;
    bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    let native = native_edit(file, limits)?.commit_run_reorder(paragraph, from, target, place)?;
    publish_format(file, native, limits)
}
