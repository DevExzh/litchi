//! Coalesce row insertions and conditional formats on one worksheet.

use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, NewNode, PathArg, Placement, Position, Result,
    TransactionError, Verb, fatal, fields,
};

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

fn candidate<'a>(item: &'a BatchItem<'_>) -> Option<(&'a str, Option<usize>)> {
    if Verb::of(item) != Verb::Add
        || !item.kind.as_deref()?.eq_ignore_ascii_case("row")
        || item.props.as_ref().is_some_and(|p| !p.is_empty())
        || item.parent.is_some() == item.path.is_some()
        || fields(item, &["parent", "path", "type", "props", "index"]).is_err()
    {
        return None;
    }
    let parent = item.parent.as_deref().or(item.path.as_deref())?;
    Some((parent, item.index.map(usize::try_from).transpose().ok()?))
}

pub(super) fn group(
    items: &mut Input<'_, '_>,
    item: &BatchItem<'_>,
    edit: &mut Edit,
    options: &super::Options,
    results: &mut Vec<ItemResult>,
) -> Result<bool> {
    if let Some(sheet) = condition(item)
        && let Some((i, next)) = items.peek()
        && *i < options.edit.semantic_limits_value().max_operations()
        && condition(next) == Some(sheet)
        && let Ok(parent) = PathArg::parse(sheet)
    {
        let limits = options.edit.semantic_limits_value();
        edit.flush_pending()?;
        let mut group = vec![item.clone()];
        while group.len() < 4096
            && group.len() < limits.max_staged_bytes() / size_of::<BatchItem<'_>>()
            && let Some((_, next)) =
                items.next_if(|(i, n)| *i < limits.max_operations() && condition(n) == Some(sheet))
        {
            group.push(next);
        }
        results
            .try_reserve(group.len())
            .map_err(|source| TransactionError::Allocation { source })?;
        conditions(edit, &parent, &group, options, results)?;
        return Ok(true);
    }
    let Some((parent, at)) = candidate(item) else {
        return Ok(false);
    };
    let Ok(path) = PathArg::parse(parent) else {
        return Ok(false);
    };
    let limits = options.edit.semantic_limits_value();
    let mut positions = vec![at];
    while positions.len() < 4096
        && positions.len() < limits.max_staged_bytes() / size_of::<Option<usize>>()
        && let Some((i, next)) = items.peek()
        && *i < limits.max_operations()
        && let Some((sheet, index)) = candidate(next)
        && sheet == parent
        && index.is_some() == at.is_some()
        && positions.last().is_some_and(|p| *p <= index)
    {
        positions.push(index);
        items.next();
    }
    if positions.len() == 1 {
        return Ok(false);
    }
    edit.flush_pending()?;
    results
        .try_reserve(positions.len())
        .map_err(|source| TransactionError::Allocation { source })?;
    apply(edit, &path, &positions, options.mode, results)?;
    Ok(true)
}

fn apply(
    edit: &mut Edit,
    parent: &PathArg<'_>,
    positions: &[Option<usize>],
    mode: BatchMode,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let outcome = |path| {
        ItemResult::Applied(Applied {
            changed: true,
            path: Some(Box::new(path)),
            warnings: Box::default(),
            found: 0,
        })
    };
    if positions.len() > 1 {
        if let Ok((paths, true)) = edit.isolated(|e| e.insert_ods(parent, positions, &[])) {
            results.extend(paths.into_iter().map(outcome));
            return Ok(());
        }
        // A failed publication changes nothing. Isolate the failing command
        // without replaying a valid prefix one row at a time.
        let (left, right) = positions.split_at(positions.len() / 2);
        apply(edit, parent, left, mode, results)?;
        return apply(edit, parent, right, mode, results);
    }
    let placement = positions[0].map_or(Placement::End, |i| Placement::Position(Position::new(i)));
    let command = NewNode::wire("row").at(placement);
    match edit.isolated(|e| e.add_command(parent.clone(), command)) {
        Ok((path, _)) => results.push(outcome(path)),
        Err(e) if mode == BatchMode::BestEffort && !fatal(&e) => {
            results.push(ItemResult::Failed(e.with_item(results.len())))
        },
        Err(e) => return Err(e.with_item(results.len())),
    }
    Ok(())
}

fn condition<'a>(item: &'a BatchItem<'_>) -> Option<&'a str> {
    let kind = item.kind.as_deref()?;
    (Verb::of(item) == Verb::Add
        && ["cellIs", "cf", "formulaCF"]
            .iter()
            .any(|s| s.eq_ignore_ascii_case(kind))
        && item.props.is_some()
        && fields(item, &["parent", "type", "props"]).is_ok())
    .then_some(item.parent.as_deref()?)
}

#[cold]
fn conditions(
    edit: &mut Edit,
    parent: &PathArg<'_>,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    if items.len() > 1 {
        if let Ok((paths, true)) = edit.isolated(|e| e.insert_ods(parent, &[], items)) {
            results.extend(paths.into_iter().map(|path| {
                ItemResult::Applied(Applied {
                    changed: true,
                    path: Some(Box::new(path)),
                    warnings: Box::default(),
                    found: 0,
                })
            }));
            return Ok(());
        }
        let (left, right) = items.split_at(items.len() / 2);
        conditions(edit, parent, left, options, results)?;
        return conditions(edit, parent, right, options, results);
    }
    let index = results.len();
    match super::apply_item(
        Some(litchi_core::FileFormat::Ods),
        edit,
        Verb::Add,
        &items[0],
        options.unsupported,
        index,
    ) {
        Ok(applied) => results.push(ItemResult::Applied(applied)),
        Err(e) if options.mode == BatchMode::BestEffort && !fatal(&e) => {
            results.push(ItemResult::Failed(e.with_item(index)))
        },
        Err(e) => return Err(e.with_item(index)),
    }
    Ok(())
}
