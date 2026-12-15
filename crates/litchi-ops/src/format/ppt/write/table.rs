//! Resolve structural table edits against one physical native table.
use super::super::elements::{Element, table};
use super::super::spec::CELL_WRITE_TABLE;
use super::{Kind, Node, Plan, Ppt, WriteCommit, elements::Action, unsupported_target};
use crate::{
    Code, Error, Result,
    placement::Placement,
    registry::Operation,
    transaction::{LimitKind, SemanticLimits},
    value::Scalar,
};
use litchi_core::{FileFormat, Position};
use litchi_ppt::slide_order::TableChange;

fn target(node: &Node<'_>) -> Result<super::NativeTarget> {
    node.native_shape_target()
        .ok_or_else(|| unsupported_target("select a top-level PPT table"))
}

fn publish(
    file: &Ppt,
    node: &Node<'_>,
    change: TableChange,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let target = target(node)?;
    super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    super::bound(
        LimitKind::StagedBytes,
        size_of_val(&target) + size_of_val(&change),
        limits.max_staged_bytes(),
    )?;
    let native =
        super::stage_structural(file, 1, limits, |edit| edit.change_table(target, change))?;
    file.check_source_for_write()?;
    super::finish_commit(file, native, limits)
}

pub(super) fn remove(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let [node] = nodes else {
        return Err(unsupported_target(
            "remove one PPT table row or column at a time",
        ));
    };
    let change = match node.element_item() {
        Some(Element::Row { row, .. }) => TableChange::RemoveRow(Position::new(*row)),
        Some(Element::Column { column, .. }) => TableChange::RemoveColumn(Position::new(*column)),
        _ => return Err(unsupported_target("remove a whole table row or column")),
    };
    publish(file, node, change, limits)
}

pub(super) fn insert(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    kind: Kind,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if parent.element() != Kind::Table || !node.props().is_empty() {
        return Err(unsupported_target(
            "insert a blank row or column under a native PPT table",
        ));
    }
    let table = table(parent)?;
    let end = if kind == Kind::Row {
        table.rows()
    } else {
        table.columns()
    };
    let at = match node.placement() {
        None | Some(Placement::End) => Position::new(end),
        Some(Placement::Start) => Position::new(0),
        Some(Placement::Position(p)) if p.get() <= end => *p,
        Some(Placement::Position(_)) => {
            return Err(super::out_of_range("position is outside the table"));
        },
        _ => {
            return Err(unsupported_target(
                "use start, end or a position for a table insertion",
            ));
        },
    };
    let change = if kind == Kind::Row {
        TableChange::InsertRow(at)
    } else {
        TableChange::InsertColumn(at)
    };
    let path = crate::path::Path::from_steps(
        parent
            .steps()
            .iter()
            .cloned()
            .map(|step| step.to_step())
            .chain(std::iter::once(
                crate::node::PathStep::at(kind.name(), at).to_step(),
            )),
    );
    Ok((publish(file, parent, change, limits)?, path))
}

pub(super) fn merge(nodes: &[Node<'_>], props: &crate::props::Props<'_>) -> Result<Vec<Plan>> {
    let [node] = nodes else {
        return Err(unsupported_target("select one top-left cell to merge"));
    };
    let Some(Element::Cell { row, column, .. }) = node.element_item() else {
        return Err(unsupported_target("select a table cell"));
    };
    let table = table(node)?;
    let Some((width, height)) = table.cell_span(*row, *column) else {
        return Err(unsupported_target(
            "select the top-left cell of the merged region",
        ));
    };
    let mut spans = [None, None];
    for (key, value) in props.iter() {
        let (_, entry) = CELL_WRITE_TABLE.resolve(key.as_str())?;
        let axis = match entry.spec.name {
            "rowspan" => 0,
            "colspan" => 1,
            _ => {
                return Err(unsupported_target(
                    "set table cell spans separately from content and formatting",
                ));
            },
        };
        entry
            .prepare(Operation::Set, value, |_, scalar| {
                let bad = || {
                    Error::new(
                        Code::InvalidValue,
                        "a table span needs one positive integer",
                    )
                    .with_format(FileFormat::Ppt)
                };
                let Some(Scalar::Int(n)) = scalar else {
                    return Err(bad());
                };
                if spans[axis]
                    .replace(usize::try_from(n).map_err(|_| bad())?)
                    .is_some()
                {
                    return Err(bad());
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ppt))?;
    }
    let change = TableChange::Merge {
        row: Position::new(*row),
        column: Position::new(*column),
        rows: spans[0].unwrap_or(height),
        columns: spans[1].unwrap_or(width),
    };
    Ok(vec![Plan::Element(Action::Table(target(node)?, change))])
}
