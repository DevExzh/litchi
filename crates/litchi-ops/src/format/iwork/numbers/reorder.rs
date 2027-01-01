//! Placement among rows or columns of the same Numbers table.

use super::{
    Chain, Code, EditError, Iwork, Node, Numbers, Package, Patch, Result, SheetSelector,
    TableSelector, destination, edit_error, node_at, push, refusal,
};
use crate::Placement;

pub(super) enum Action<'a, 'q> {
    Move(&'a Placement<'q>),
    Swap(&'a Node<'q>),
}

pub(super) fn apply(
    file: &Iwork,
    chain: &mut Chain<Package>,
    source: &Node<'_>,
    action: Action<'_, '_>,
) -> Result<()> {
    let kind = source.item().type_name();
    let rows = kind == "row";
    let [sheet, table, row, col] = source.item().leaf().map(|i| i as usize);
    let from = if rows { row } else { col };
    let incompatible = || {
        refusal(
            Code::InvalidArgument,
            "choose two rows or two columns of the same Numbers table",
        )
    };
    let index = |anchor: &Node<'_>| {
        let [s, t, r, c] = anchor.item().leaf().map(|i| i as usize);
        if (sheet, table, kind) != (s, t, anchor.item().type_name()) {
            return Err(incompatible());
        }
        Ok(if rows { r } else { c })
    };
    let to = match action {
        Action::Move(placement) => {
            if let Placement::Into(parent, _) = placement {
                let parent = node_at::<Numbers>(file, parent)?;
                let [s, t, _, _] = parent.item().leaf().map(|i| i as usize);
                if parent.item().type_name() != "table" || (s, t) != (sheet, table) {
                    return Err(incompatible());
                }
            }
            let leaf = chain.package.sheets()[sheet]
                .tables()
                .nth(table)
                .ok_or_else(incompatible)?;
            let count = if rows {
                leaf.row_count()
            } else {
                leaf.column_count()
            };
            destination(from, count as usize, placement, |path| {
                index(&node_at::<Numbers>(file, path)?)
            })?
        },
        Action::Swap(other) => index(other)?,
    };
    if from == to {
        return Ok(());
    }
    let error = |e| edit_error(EditError::Topology(e));
    let edit = chain
        .package
        .edit_table_topology(SheetSelector::index(sheet), TableSelector::index(table))
        .map_err(error)?;
    let edit = match (rows, matches!(action, Action::Swap(_))) {
        (true, false) => edit.move_row(from, to),
        (false, false) => edit.move_column(from, to),
        (true, true) => edit.swap_rows(from, to),
        (false, true) => edit.swap_columns(from, to),
    }
    .map_err(error)?;
    let (next, patch) = edit.commit().map_err(error)?.into_parts();
    push(chain, next, Patch::Topology(patch));
    Ok(())
}
