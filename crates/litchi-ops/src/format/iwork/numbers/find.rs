use super::super::find::{Scope, Search, commit_text, record};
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
        let whole = scope.contains(&(Kind::Workbook as u8, [0; 4]))
            || scope.contains(&(Kind::Sheet as u8, [sheet as u32, 0, 0, 0]));
        // Like the sheet projection, tolerate an unavailable optional
        // inventory. Once a text owner is listed its errors are material.
        if whole && let Ok(drawables) = package.sheet_drawable_list(sheet) {
            for item in drawables.iter().filter(|item| item.kind().has_text()) {
                use litchi_numbers::sheet::drawable::plain_text::Error;
                let selector = item.selector();
                let error = |e: Error| {
                    let code = match e {
                        Error::Limit { .. } => crate::Code::LimitExceeded,
                        Error::Allocation { .. } => crate::Code::InternalError,
                        _ => crate::Code::UnsupportedCapability,
                    };
                    crate::Error::new(
                        code,
                        format!(
                            "sheet {} {:?} {}: {e}",
                            sheet + 1,
                            item.kind(),
                            item.kind_selector().as_index() + 1
                        ),
                    )
                };
                let edit = chain
                    .package
                    .edit_sheet_drawable_plain_text(sheet, selector)
                    .map_err(error)?;
                if let Some(change) = search.rewrite(edit.text())? {
                    commit_text!(chain, change, error, Ok(edit), set);
                }
            }
        }
        for (table, grid) in page.tables().enumerate() {
            let mut changes = Vec::new();
            let mut matches = Vec::new();
            let (s, t) = (sheet as u32, table as u32);
            let all = whole || scope.contains(&(Kind::Table as u8, [s, t, 0, 0]));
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
