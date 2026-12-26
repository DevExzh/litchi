//! Combine contiguous row insertions on one XLS tab. Preserve the original
//! commands for warning-mode retries and exact failure attribution.
use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, Verb, apply_item,
    fatal, fields,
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
        let mut split = items.len() / 2;
        if let Ok(paths) = edit.insert_xls_rows(items, &mut split) {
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
        let (a, b) = items.split_at(split);
        apply(a, edit, options, results)?;
        return apply(b, edit, options, results);
    }
    let index = results.len();
    results.push(
        match apply_item(
            Some(FileFormat::Xls),
            edit,
            Verb::Add,
            &items[0],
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
