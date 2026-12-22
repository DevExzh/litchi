use super::{
    BTreeMap, Chain, Change, Edit, LeafPatch, Package, Result, SheetSelector, TableSelector,
    cells_error,
};

/// Stage each table's changes on one cell transaction, tables in document
/// order.
pub(crate) fn commit_cells(
    chain: &mut Chain<Package>,
    cells: BTreeMap<(usize, usize), Vec<Change>>,
) -> Result<()> {
    for ((sheet, table), changes) in cells {
        commit_table(chain, sheet, table, changes, &[])?;
    }
    Ok(())
}

pub(super) fn commit_table(
    chain: &mut Chain<Package>,
    sheet: usize,
    table: usize,
    changes: Vec<Change>,
    matches: &[(super::At, Vec<std::ops::Range<usize>>)],
) -> Result<()> {
    let mut edit: Edit<'_> = chain
        .package
        .edit_table_cells(SheetSelector::index(sheet), TableSelector::index(table))
        .map_err(cells_error)?;
    edit = edit.extend(changes).map_err(cells_error)?;
    let commit = edit.commit_replacements(matches).map_err(cells_error)?;
    let patch = commit.patch().clone();
    let changed = !patch.is_noop();
    chain.push(
        commit.into_package(),
        LeafPatch::NumbersCells(patch),
        changed,
    );
    Ok(())
}
