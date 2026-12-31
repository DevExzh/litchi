//! Positions in a Writer table. Columns are expanded declarations, cells and
//! rows are stored children. Resolve all anchors before editing the source.
use super::{
    Code, Commit, Kind, LimitKind, Nav, NewNode, Node, NodeId, Odt, Path, PathArg, Placement,
    Result, SemanticLimits, admit_kind, body_node, bound, child_path, finish, leaf, parent_of,
    placement_in, refusal, text_error,
};
use crate::format::odt::{node::Part, parts::column_count};
use litchi_odt::body::GridEdit;

fn ordinal(n: &Node<'_>) -> Result<usize> {
    n.address()
        .steps()
        .last()
        .map(|s| s.ordinal as usize)
        .ok_or_else(parent_error)
}

fn parent_error() -> crate::Error {
    refusal(
        Code::UnsupportedType,
        "choose a sibling in the same Writer row or table",
    )
}

fn position(
    file: &Odt,
    parent: &Node<'_>,
    kind: Kind,
    at: Option<&Placement<'_>>,
    moving: Option<&Node<'_>>,
) -> Result<usize> {
    if kind != Kind::Column {
        return placement_in(file, parent, kind, at, moving.and_then(Node::id)).map(|(_, i)| i);
    }
    let table = parent
        .id()
        .filter(|_| parent.kind == Kind::Table)
        .ok_or_else(parent_error)?;
    let count = column_count(file, table)?
        .checked_sub(usize::from(moving.is_some()))
        .ok_or_else(parent_error)?;
    let index = match at {
        None | Some(Placement::End | Placement::Into(_, None)) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(p) | Placement::Into(_, Some(p))) => p.get(),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let anchor = crate::path::resolve::get(&Nav::writing(file), path)?;
            let Some(Part::Column(id, col)) = anchor.part() else {
                return Err(parent_error());
            };
            if id != table {
                return Err(parent_error());
            }
            let col = col as usize;
            let source = moving.map(ordinal).transpose()?;
            if source == Some(col) {
                return Ok(col);
            }
            col + usize::from(matches!(at, Some(Placement::After(_))))
                - usize::from(source.is_some_and(|i| i < col))
        },
    };
    if index > count {
        return Err(refusal(
            Code::OutOfRange,
            "the Writer column position is outside the table",
        ));
    }
    Ok(index)
}

fn publish(
    file: &Odt,
    parent: NodeId,
    action: GridEdit,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = file.body_edit()?;
    edit.edit_grid(parent, action).map_err(text_error)?;
    finish(file, edit, 1, limits)
}

pub(super) fn add(
    file: &Odt,
    parent: &PathArg<'_>,
    kind: Kind,
    new: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let parent = body_node(
        file,
        match new.placement() {
            Some(Placement::Into(p, _)) => p,
            _ => parent,
        },
    )?;
    if !matches!(
        (parent.kind, kind),
        (Kind::Table, Kind::Row | Kind::Column) | (Kind::Row, Kind::Cell)
    ) {
        return Err(parent_error());
    }
    admit_kind(kind, new.props())?;
    let at = position(file, &parent, kind, new.placement(), None)?;
    let id = leaf(&parent)?.id();
    let action = if let Some(source) = new.copy_source() {
        let src = body_node(file, &PathArg::parse(source)?)?;
        if src.kind != Kind::Row || leaf(&src)?.parent().is_none_or(|p| p.id() != id) {
            return Err(refusal(
                Code::UnsupportedType,
                "copy a Writer row within its own table",
            ));
        }
        GridEdit::CopyRow {
            from: ordinal(&src)?,
            to: at,
        }
    } else {
        GridEdit::Insert(at)
    };
    let commit = publish(file, id, action, limits)?;
    super::format_added(
        commit,
        child_path(&parent, kind, at),
        new.props().clone(),
        limits,
    )
}

pub(super) fn remove(file: &Odt, target: &Node<'_>, limits: &SemanticLimits) -> Result<Commit> {
    let parent = match target.part() {
        Some(Part::Column(id, _)) => id,
        _ => leaf(target)?.parent().ok_or_else(parent_error)?.id(),
    };
    publish(file, parent, GridEdit::Remove(ordinal(target)?), limits)
}

pub(super) fn relocate(
    file: &Odt,
    target: &Node<'_>,
    at: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    let parent = parent_of(file, target)?;
    if let Placement::Into(path, _) = at
        && body_node(file, path)?.id() != parent.id()
    {
        if target.kind == Kind::Row {
            return Ok(None);
        }
        return Err(parent_error());
    }
    if target.kind == Kind::Row {
        // Ordinary compact rows travel as one original source range.
        let row = leaf(target)?.xml();
        if !leaf(&parent)?.xml().contains("number-rows-spanned")
            && !row.contains(">\n")
            && !row.contains("> <")
        {
            return Ok(None);
        }
        if let Placement::Before(path) | Placement::After(path) = at
            && leaf(&body_node(file, path)?)?.parent().map(|p| p.id()) != parent.id()
        {
            return Ok(None);
        }
    }
    let from = ordinal(target)?;
    let to = position(file, &parent, target.kind, Some(at), Some(target))?;
    let action = if target.kind == Kind::Row {
        GridEdit::MoveRow { from, to }
    } else {
        GridEdit::Move { from, to }
    };
    publish(file, leaf(&parent)?.id(), action, limits).map(Some)
}
