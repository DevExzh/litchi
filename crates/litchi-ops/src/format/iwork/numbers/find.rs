use super::super::find::{Scope, Search};
use super::{
    BTreeMap, CellValue, Chain, Change, Commit, FormulaCachedValue, Input, Iwork, Kind, Owner,
    Package, Result, TargetArg, Targets, commit_cells, finish, targets,
};

/// Walk the sparse cell stores once, even for a selector naming many cells.
pub(in crate::format::iwork) fn find(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    search: &mut Search<'_>,
) -> Result<Commit> {
    let mut scope = Scope::new();
    if let Targets::Nodes(nodes) = targets(file, target, search.limits)? {
        for node in nodes {
            scope.insert((node.kind_ordinal(), node.item().leaf()));
        }
    }
    let mut cells = BTreeMap::<_, Vec<_>>::new();
    for (sheet, page) in package.sheets().iter().enumerate() {
        for (table, grid) in page.tables().enumerate() {
            let (s, t) = (sheet as u32, table as u32);
            let all = scope.contains(&(Kind::Workbook as u8, [0; 4]))
                || scope.contains(&(Kind::Sheet as u8, [s, 0, 0, 0]))
                || scope.contains(&(Kind::Table as u8, [s, t, 0, 0]));
            for cell in grid.iter_cells() {
                let at = cell.position();
                let (r, c) = (at.row(), at.column());
                if !all
                    && !scope.contains(&(Kind::Cell as u8, [s, t, r, c]))
                    && !scope.contains(&(Kind::Row as u8, [s, t, r, 0]))
                    && !scope.contains(&(Kind::Column as u8, [s, t, 0, c]))
                {
                    continue;
                }
                if let CellValue::Text(value) = cell.value() {
                    if let Some(change) = search.rewrite(value)? {
                        let input = Input::Text(change.text);
                        cells
                            .entry((sheet, table))
                            .or_default()
                            .push(Change::set(at, input));
                    }
                } else if let Some(FormulaCachedValue::Text(text)) = cell.formula_cache() {
                    search.fixed(text)?;
                }
            }
        }
    }
    let mut chain = Chain::new(package.clone());
    commit_cells(&mut chain, cells)?;
    finish(
        file,
        chain.changed,
        Owner::Numbers(chain.package),
        chain.patches,
        1,
        search.limits,
    )
}
