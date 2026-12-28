//! Direct slide-table cell assignments.

use super::super::super::At;
use super::super::Kind;
use super::{
    Commit, Iwork, LimitKind, Package, Pending, Position, Props, SemanticLimits, TargetArg, bound,
    publish, table_cell_value,
};

/// A one-value set of a slide-table cell named by the direct path
/// `/slide[N]/table[M]/tr[R]/tc[C]` (exactly those step names, each with one
/// positional index), without expanding the grid: the slide's part
/// locates the table's drawable through its stand-in, and the leaf writer
/// checks the cell against the table. `None` sends any other target, and any
/// failure, to the general route, which reports it (the leaf refuses a cell
/// outside the table, `InvalidSpan`, so the general route reports the
/// missing path).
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
    let [slide, table, row, column] = path.steps() else {
        return None;
    };
    if !path.is_absolute()
        || slide.name() != "slide"
        || table.name() != "table"
        || row.name() != "tr"
        || column.name() != "tc"
    {
        return None;
    }
    let [slide, table, row, column] =
        [slide, table, row, column].map(|step| step.index().map(Position::get));
    let (slide, table, row, column) = (slide?, table?, row?, column?);
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets()).ok()?;
    bound(LimitKind::Operations, 1, limits.max_operations()).ok()?;
    file.checked_tree().ok()?;
    let slide_at = file.kids(At::ROOT).get(slide)?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Table);
    let table_at = file
        .kids(slide_at)
        .iter()
        .filter(|&child| file.kind_at(child) == ordinal)
        .nth(table)?;
    if let Ok(read) = package.slide_table_cells(slide, table)
        && super::super::super::write::same_stored_cell(&read, row, column, key, value)
    {
        return super::super::super::write::finish_with_patch(
            file,
            file.owner().clone(),
            super::super::super::write::Patch::Unchanged,
            1,
            limits,
        )
        .ok();
    }
    let mut pending = Pending::default();
    let [slide, _, _, drawable] = file.stand_in(table_at).leaf().map(|value| value as usize);
    let cell = table_cell_value(key, value).ok()?;
    pending.cells.insert(
        (
            slide,
            drawable,
            u32::try_from(row).ok()?,
            u32::try_from(column).ok()?,
        ),
        (cell, 0),
    );
    publish(file, package, pending, 1, limits)
        .ok()
        .map(|(commit, _)| commit)
}
