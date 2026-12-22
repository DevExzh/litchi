use super::super::find::{Scope, Search, record};
use super::{
    CellValue, Chain, Change, Commit, Input, Iwork, Kind, Owner, Package, Result, TargetArg,
    Targets, commit::commit_table, targets,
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
    let mut chain = Chain::new(package.clone());
    for (sheet, page) in package.sheets().iter().enumerate() {
        for (table, grid) in page.tables().enumerate() {
            let mut changes = Vec::new();
            let mut matches = Vec::new();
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
                        changes.push(Change::set(at, input));
                        matches.push((at, change.spans));
                    }
                }
            }
            if !changes.is_empty() {
                commit_table(&mut chain, sheet, table, changes, &matches).map_err(|e| {
                    let cell = matches[0].0;
                    super::super::find::at(
                        e,
                        format_args!(
                            "/sheet[{}]/table[{}] matches starting at row {}, column {}",
                            sheet + 1,
                            table + 1,
                            cell.row() + 1,
                            cell.column() + 1
                        ),
                    )
                })?;
                record(&mut chain.patches)?;
            }
        }
    }
    search.finish(file, Owner::Numbers(chain.package), chain.changed)
}
