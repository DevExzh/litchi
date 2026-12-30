//! Resolve table structure edits in physical row and cell order.
use super::{
    Change, Item, Kind, Nav, Node, Placement, Position, Result, SemanticLimits, WriteCommit,
    add_property, out_of_range, unsupported_target,
};
use litchi_odp::scene::{GridAxis, GridEdit, ObjectRef};

struct Line<'a> {
    table: &'a ObjectRef,
    axis: GridAxis,
    count: usize,
}

fn address(item: &Item) -> Result<(&ObjectRef, GridAxis, usize)> {
    Ok(match item {
        Item::Row(t, i) => (t, GridAxis::Row, *i),
        Item::Column(t, i) => (t, GridAxis::Column, *i),
        Item::Cell(t, r, i) => (t, GridAxis::Cell(*r), *i),
        _ => return Err(unsupported_target("choose an ODP row, column or cell")),
    })
}

impl<'a> Line<'a> {
    fn new(node: &Node<'_>, table: &'a ObjectRef, axis: GridAxis) -> Result<Self> {
        let grid = node
            .scene()
            .object(table)
            .and_then(|o| o.table())
            .ok_or_else(|| unsupported_target("choose a table"))?;
        let count = match axis {
            GridAxis::Row => grid.rows().len(),
            GridAxis::Column => grid.columns(),
            GridAxis::Cell(r) => grid.rows()[r].cells().len(),
            _ => return Err(unsupported_target("choose an ODP row, column or cell")),
        };
        Ok(Self { table, axis, count })
    }

    fn sibling(&self, node: &Node<'_>) -> Result<usize> {
        let (table, axis, i) = address(node.item())?;
        if self.table != table || self.axis != axis {
            return Err(unsupported_target(
                "choose a sibling in the same ODP table or row",
            ));
        }
        Ok(i)
    }

    fn slot(&self, node: &Node<'_>, place: &Placement<'_>, from: Option<usize>) -> Result<usize> {
        let end = self.count.saturating_sub(usize::from(from.is_some()));
        let nav = Nav::new(node.file());
        let index = match place {
            Placement::Start => 0,
            Placement::End => end,
            Placement::Position(i) => i.get(),
            Placement::Before(path) | Placement::After(path) => {
                let gap = self.sibling(&crate::path::resolve::get(&nav, path)?)?
                    + usize::from(matches!(place, Placement::After(_)));
                gap - usize::from(from.is_some_and(|i| i < gap))
            },
            Placement::Into(path, i) => {
                let parent = crate::path::resolve::get(&nav, path)?;
                let same = match (self.axis, parent.item()) {
                    (GridAxis::Cell(row), Item::Row(t, r)) => self.table == t && row == *r,
                    (GridAxis::Column | GridAxis::Row, Item::Object(t, Kind::Table)) => {
                        self.table == t
                    },
                    _ => false,
                };
                if !same {
                    return Err(unsupported_target("move within the same ODP table or row"));
                }
                i.map_or(end, Position::get)
            },
        };
        if index > end {
            return Err(out_of_range("the ODP table position is outside the grid"));
        }
        Ok(index)
    }

    fn change(&self, index: usize, edit: GridEdit) -> Change {
        Change::EditGrid {
            table: self.table.clone(),
            axis: self.axis,
            index,
            edit,
        }
    }
}

pub(super) fn add(
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    kind: &str,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let (t, axis, k) = match (parent.item(), kind) {
        (Item::Object(t, Kind::Table), "tr" | "row") => (t, GridAxis::Row, Kind::Row),
        (Item::Object(t, Kind::Table), "col" | "column") => (t, GridAxis::Column, Kind::Col),
        (Item::Row(t, row), "tc" | "cell") => (t, GridAxis::Cell(*row), Kind::Cell),
        _ => {
            return Err(unsupported_target(
                "add a row or column to a table, or a cell to a row",
            ));
        },
    };
    let line = Line::new(parent, t, axis)?;
    let index = line.slot(parent, node.placement().unwrap_or(&Placement::End), None)?;
    let text = if node.props().is_empty() {
        String::new()
    } else if k == Kind::Cell {
        super::admit(parent.file(), None, k, node.props(), limits)?
            .text
            .unwrap_or_default()
    } else {
        let (key, _) = node.props().iter().next().expect("nonempty properties");
        return Err(add_property(
            key.as_str(),
            "add a blank row or column, then set its cells",
        ));
    };
    let change = line.change(index, GridEdit::Insert(text));
    let commit = super::commit_changes(parent.file(), &[change], limits)?;
    Ok((commit, super::drawing_path(parent, k, index)))
}

pub(super) fn move_to(node: &Node<'_>, place: &Placement<'_>) -> Result<Change> {
    let (t, axis, i) = address(node.item())?;
    let line = Line::new(node, t, axis)?;
    Ok(line.change(i, GridEdit::Move(line.slot(node, place, Some(i))?)))
}

pub(super) fn swap(left: &Node<'_>, right: &Node<'_>) -> Result<Change> {
    let (t, axis, i) = address(left.item())?;
    let line = Line::new(left, t, axis)?;
    Ok(line.change(i, GridEdit::Swap(line.sibling(right)?)))
}

pub(super) fn remove(node: &Node<'_>) -> Result<Change> {
    let (t, axis, i) = address(node.item())?;
    Ok(Line::new(node, t, axis)?.change(i, GridEdit::Remove))
}
