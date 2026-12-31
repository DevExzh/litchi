//! Dispatch one resolved removal selection to the owning PPT transaction.
use super::{
    Kind, Position, Ppt, Result, SemanticLimits, TargetArg, WriteCommit, admit_structural_targets,
    commit_structural, connector, elements, equations, finish_commit, resolve_remove_nodes,
    slide_targets, stage_structural, table, unsupported_target,
};

/// Remove one slide or every slide selected by a scoped query.
///
/// Resolution is completed against the immutable source before the native edit
/// is created.  Positions are then removed in descending order so each native
/// position still refers to the source catalog selected by the caller.  The
/// native transaction remains failure-atomic and owns all slide-list and
/// outline-record dependency handling.
pub(crate) fn remove_with_limits(
    file: &Ppt,
    target: TargetArg<'_>,
    limits: &SemanticLimits,
    removals: Option<(&mut litchi_ppt::package::edit::SlideRemovals, usize)>,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    let nodes = resolve_remove_nodes(
        file,
        &target,
        limits,
        removals.as_ref().map(|(pending, _)| &**pending),
    )?;
    if nodes.iter().all(|n| {
        matches!(
            n.element(),
            Kind::Connector
                | Kind::Shape
                | Kind::Ole
                | Kind::Audio
                | Kind::Video
                | Kind::Media
                | Kind::Chart
                | Kind::Picture
                | Kind::Table
                | Kind::Group
        )
    }) {
        return connector::remove(file, &nodes, limits);
    }
    if nodes
        .iter()
        .all(|n| matches!(n.element(), Kind::Run | Kind::LineBreak))
    {
        return elements::remove_text(file, &nodes, limits);
    }
    if nodes.iter().any(|node| node.element() == Kind::Notes) {
        let [node] = nodes.as_slice() else {
            return Err(unsupported_target("remove one notes page at a time"));
        };
        admit_structural_targets(1, limits)?;
        let slide = node
            .slide()
            .ok_or_else(|| unsupported_target("notes target has no slide"))?;
        let native = stage_structural(file, 1, limits, |edit| edit.remove_notes_page(slide))?;
        file.check_source_for_write()?;
        return finish_commit(file, native, limits);
    }
    if nodes
        .first()
        .is_some_and(|node| node.element() == Kind::Comment)
    {
        if nodes.iter().any(|node| node.element() != Kind::Comment) {
            return Err(unsupported_target(
                "one PPT removal cannot mix comments with other targets",
            ));
        }
        return elements::remove_comments(file, &nodes, limits);
    }
    if nodes
        .first()
        .is_some_and(|node| node.element() == Kind::Hyperlink)
    {
        if nodes.iter().any(|node| node.element() != Kind::Hyperlink) {
            return Err(unsupported_target(
                "one PPT removal cannot mix hyperlinks with other targets",
            ));
        }
        return elements::remove_hyperlinks(file, &nodes, limits);
    }
    if nodes
        .first()
        .is_some_and(|node| node.element() == Kind::Equation)
    {
        if nodes.iter().any(|node| node.element() != Kind::Equation) {
            return Err(unsupported_target(
                "one PPT removal cannot mix equations with other targets",
            ));
        }
        return equations::remove_equations(file, &nodes, limits);
    }
    if nodes
        .iter()
        .any(|node| matches!(node.element(), Kind::Row | Kind::Col | Kind::Cell))
    {
        return table::remove(file, &nodes, limits);
    }
    let mut positions = slide_targets(nodes, limits)?;
    admit_structural_targets(positions.len(), limits)?;
    positions.sort_unstable_by(|left, right| right.cmp(left));
    let mut single = litchi_ppt::package::edit::SlideRemovals::default();
    let (checks, index) = removals.unwrap_or((&mut single, 0));
    checks.follow_successors();
    let native = commit_structural(
        file,
        positions.len(),
        limits,
        Some((checks, index)),
        &mut |edit| {
            for &position in &positions {
                edit.remove_slide(Position::new(position))?;
            }
            Ok(())
        },
    )?;
    file.check_source_for_write()?;
    finish_commit(file, native, limits)
}
