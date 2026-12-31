//! Group XLS row insertions and independent scalar edits. Preserve the original
//! commands for warning-mode retries and exact failure attribution.
use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, Verb, apply_item,
    fatal, fields, set_fields,
};

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

fn row<'a>(item: &'a BatchItem<'_>) -> Option<(&'a str, Option<i32>, usize)> {
    if Verb::of(item) != Verb::Add
        || !item.kind.as_deref()?.eq_ignore_ascii_case("row")
        || item.path.is_some() == item.parent.is_some()
        || fields(item, &["parent", "path", "type", "props", "index"]).is_err()
    {
        return None;
    }
    // A bare explicit insertion may only move existing records without
    // materializing a ROW. Keep that distinction on the single-item path.
    if item.index.is_some() && item.props.as_ref().is_none_or(|p| p.is_empty()) {
        return None;
    }
    let parent = item.parent.as_deref().or(item.path.as_deref())?;
    let mut cost = size_of::<BatchItem<'_>>() + parent.len();
    if let Some(props) = &item.props {
        if props.len() > 3 {
            return None;
        }
        for (k, v) in props.iter() {
            if matches!(v, crate::PropValue::List(_)) {
                return None;
            }
            cost = cost.saturating_add(k.as_str().len() + v.as_text().map_or(0, str::len));
        }
    }
    Some((parent, item.index, cost))
}

#[inline(never)]
pub(super) fn group<'i>(
    items: &mut Input<'_, 'i>,
    item: &mut BatchItem<'i>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<bool> {
    let Some((parent, at, bytes)) = row(item) else {
        return Ok(false);
    };
    let limits = options.edit.semantic_limits_value();
    let mut budget = limits.max_staged_bytes().saturating_sub(bytes);
    let mut run = Vec::new();
    let mut reverse = false;
    while let Some((i, next)) = items.peek()
        && *i < limits.max_operations()
        && let Some((sheet, pos, bytes)) = row(next)
        && sheet == parent
        && pos.is_some() == at.is_some()
        && let Some(left) = budget.checked_sub(bytes)
    {
        let offset = run.len() + 1;
        if offset == 1 {
            reverse = pos == at;
        }
        if at.is_some_and(|n| pos != n.checked_add(if reverse { 0 } else { offset as i32 })) {
            break;
        }
        budget = left;
        run.push(items.next().expect("peeked row").1);
    }
    if run.is_empty() {
        return Ok(false);
    }
    run.insert(0, std::mem::take(item));
    edit.flush_pending()?;
    apply(&run, edit, options, results)?;
    Ok(true)
}

fn apply(
    items: &[BatchItem<'_>],
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    if items.len() > 1 {
        if let Ok(paths) = edit.insert_xls_rows(items) {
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
        let (a, b) = items.split_at(items.len() / 2);
        apply(a, edit, options, results)?;
        return apply(b, edit, options, results);
    }
    single(&items[0], edit, options, results)
}

fn single(
    item: &BatchItem<'_>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    results.push(
        match apply_item(
            Some(FileFormat::Xls),
            edit,
            Verb::of(item),
            item,
            options.unsupported,
            index,
        ) {
            Ok(item) => ItemResult::Applied(item),
            Err(e) if options.mode == BatchMode::BestEffort && !fatal(&e) => {
                ItemResult::Failed(e.with_item(index))
            },
            Err(e) => return Err(e.with_item(index)),
        },
    );
    Ok(())
}

fn input<'a>(item: &'a BatchItem<'_>) -> Option<(&'a str, &'a crate::Props<'a>, usize)> {
    use crate::PropValue;
    if Verb::of(item) != Verb::Set {
        return None;
    }
    let (path, props) = set_fields(item).ok()?;
    let [(key, value @ (PropValue::Int(_) | PropValue::Number(_) | PropValue::Bool(_)))] =
        props.as_slice()
    else {
        return None;
    };
    key.eq_ignore_ascii_case("value").then_some((
        path,
        props,
        size_of_val(item) + size_of_val(value) + path.len() + key.as_str().len(),
    ))
}

// Bound the number of live native patch operations as well as the wire
// bytes. Each scalar has a forward and inverse even for a tiny command.
const INPUT_WINDOW: usize = 64;

// Stage only a compatible prefix. Retain each consumed item until the
// native commit succeeds so a failed publication can run once as singles.
pub(super) fn values<'i>(
    items: &mut Input<'_, 'i>,
    first: &BatchItem<'_>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
    history: &mut crate::transaction::ReadHistory,
) -> Result<bool> {
    let limits = options.edit.semantic_limits_value();
    let Some((path, props, cost)) = input(first) else {
        return Ok(false);
    };
    let mut budget = limits.max_staged_bytes().saturating_sub(cost);
    if !items.peek().is_some_and(|(i, next)| {
        *i < limits.max_operations() && input(next).is_some_and(|(_, _, n)| n <= budget)
    }) {
        return Ok(false);
    }
    let start = results.len();
    if start > 1 {
        edit.batch_revision(history)?;
    }
    let mut retry = Vec::new();
    let applied = |changed| {
        ItemResult::Applied(Applied {
            changed,
            path: None,
            warnings: Box::default(),
            found: 0,
        })
    };
    let attempt = edit.isolated(|edit| {
        let Some(changed) = edit.stage_xls_input(path, props, start) else {
            return Ok(false);
        };
        results.push(applied(changed));
        while retry.len() + 1 < INPUT_WINDOW
            && let Some((index, next)) = items.peek()
            && *index < limits.max_operations()
            && let Some((path, props, cost)) = input(next)
            && let Some(left) = budget.checked_sub(cost)
            && retry.try_reserve(1).is_ok()
            && results.try_reserve(1).is_ok()
            && let Some(changed) = edit.stage_xls_input(path, props, *index)
        {
            budget = left;
            results.push(applied(changed));
            retry.push(items.next().expect("peeked input").1);
        }
        if !retry.is_empty() && items.peek().is_some() {
            edit.finish_xls_inputs()?;
        }
        Ok(true)
    });
    if let Ok((used, _)) = attempt {
        return Ok(used);
    }
    results.truncate(start);
    for item in std::iter::once(first).chain(&retry) {
        let index = results.len();
        if index > 1 {
            edit.batch_revision(history)?;
        }
        edit.wire_item = Some(index);
        single(item, edit, options, results)?;
    }
    Ok(true)
}
