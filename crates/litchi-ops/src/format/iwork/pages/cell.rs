//! Direct body-table cell assignments.

use super::super::At;
use super::{
    Chain, Commit, Iwork, Kind, LimitKind, Owner, Package, Position, Props, SemanticLimits,
    TargetArg, bound, commit_cells, finish, table_value,
};

/// A one-value set of a body-table cell named by the direct path
/// `/body/tbl[N]/tr[R]/tc[C]` (`table` for `tbl`; each of the last three
/// steps with one positional index, `body` with none), without expanding
/// the grid: the body lists the table's stand-in, and the leaf
/// transaction checks the cell against the table. `None` sends any other
/// target, and any failure, to the general route, which reports it.
pub(super) fn direct_cell(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Option<Commit> {
    let mut entries = props.iter();
    let (Some((key, value)), None) = (entries.next(), entries.next()) else {
        return None;
    };
    let key = key.as_str();
    if key != "text" && key != "value" {
        return None;
    }
    let path = target.path()?.path();
    let [body, table, row, column] = path.steps() else {
        return None;
    };
    if !path.is_absolute()
        || body.name() != "body"
        || !body.predicates().is_empty()
        || !matches!(table.name(), "tbl" | "table")
        || row.name() != "tr"
        || column.name() != "tc"
    {
        return None;
    }
    let [table, row, column] = [table, row, column].map(|step| step.index().map(Position::get));
    let (table, row, column) = (table?, row?, column?);
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets()).ok()?;
    bound(LimitKind::Operations, 1, limits.max_operations()).ok()?;
    file.checked_tree().ok()?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Body);
    let body_at = file
        .kids(At::ROOT)
        .iter()
        .find(|&child| file.kind_at(child) == ordinal)?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Table);
    let table_at = file
        .kids(body_at)
        .iter()
        .filter(|&child| file.kind_at(child) == ordinal)
        .nth(table)?;
    let index = file.stand_in(table_at).leaf()[0] as usize;
    if let Ok(read) = package.body_table_cells(super::BodyTableSelector::index(index))
        && super::super::write::same_stored_cell(&read, row, column, key, value)
    {
        return super::super::write::finish_with_patch(
            file,
            file.owner().clone(),
            super::super::write::Patch::Unchanged,
            1,
            limits,
        )
        .ok();
    }
    let mut chain = Chain::new(package.clone());
    let value = table_value(key, value).ok()?;
    let values = vec![(u32::try_from(row).ok()?, u32::try_from(column).ok()?, value)];
    commit_cells(&mut chain, index, values).ok()?;
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )
    .ok()
}
