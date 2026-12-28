//! RTF style, fill and script refusals can surface only when a joined
//! native edit is published. Keep that publication inside a savepoint so
//! warning mode can retry the refused assignment on its own.

use super::{
    Applied, BatchItem, Code, Edit, ItemResult, Result, Unsupported, Verb, apply_item, set_fields,
};
use litchi_core::FileFormat;

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    Verb::of(item) == Verb::Set
        && item
            .props
            .as_ref()
            .is_some_and(crate::format::rtf::write::coalesce::deferred_set)
}

fn single(edit: &mut Edit, item: &BatchItem<'_>, index: usize) -> Result<Applied> {
    apply_item(
        Some(FileFormat::Rtf),
        edit,
        Verb::Set,
        item,
        Unsupported::Warn,
        index,
    )
    .map_err(|e| e.with_item(index))
}

pub(super) fn apply(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let first = results.len();
    if let [item] = items {
        results.push(ItemResult::Applied(single(edit, item, first)?));
        return Ok(());
    }
    let attempt = edit.isolated(|edit| {
        for item in items {
            let index = results.len();
            let (path, props) = set_fields(item).map_err(|e| e.with_item(index))?;
            let joined = match edit.coalesce_set(path, props, index) {
                Ok(joined) => joined,
                Err(e) if e.item().is_some() => return Err(e),
                Err(e) if e.code() == Code::UnsupportedProperty => {
                    if let Some(applied) = super::warnings::retry_join(
                        Some(FileFormat::Rtf),
                        edit,
                        path,
                        props,
                        index,
                        e,
                    )? {
                        results.push(ItemResult::Applied(applied));
                        continue;
                    }
                    None
                },
                Err(e) => return Err(e.with_item(index)),
            };
            let applied = if let Some(changed) = joined {
                Applied {
                    changed,
                    path: None,
                    warnings: Box::default(),
                    found: 0,
                }
            } else {
                single(edit, item, index)?
            };
            results.push(ItemResult::Applied(applied));
        }
        Ok(())
    });
    match attempt {
        Ok(_) => Ok(()),
        Err(e) if e.code() == Code::UnsupportedProperty => {
            results.truncate(first);
            let (left, right) = items.split_at(items.len() / 2);
            apply(edit, left, results)?;
            apply(edit, right, results)
        },
        Err(e) => Err(e),
    }
}

pub(super) fn paragraph_add(item: &BatchItem<'_>) -> bool {
    item.parent.as_deref().or(item.path.as_deref()) == Some("/body")
        && item.kind.as_deref().is_some_and(|kind| {
            kind.eq_ignore_ascii_case("paragraph") || kind.eq_ignore_ascii_case("p")
        })
}

fn single_add(
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &super::Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    let result = apply_item(
        Some(FileFormat::Rtf),
        edit,
        Verb::Add,
        item,
        options.unsupported,
        index,
    );
    results.push(match result {
        Ok(done) => ItemResult::Applied(done),
        Err(e) if options.mode == super::BatchMode::Atomic || super::fatal(&e) => {
            return Err(e.with_item(index));
        },
        Err(e) => ItemResult::Failed(e.with_item(index)),
    });
    Ok(())
}

/// Check a suspected refusal against the accepted prefix. Roll back the
/// prefix too, so one discarded command does not split the body history.
fn confirm(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
    known: &[(usize, ItemResult)],
    at: usize,
    refusal: &super::Error,
) -> Option<Result<ItemResult>> {
    let first = results.len();
    let item = items.get(at.checked_sub(first)?)?;
    let mut outcome = None;
    let _ = edit.isolated(|edit| {
        attempt(edit, &items[..at - first], options, results, known)?;
        outcome = Some(
            single_add(edit, item, options, results)
                .map(|()| results.pop().expect("single command recorded its result")),
        );
        Err::<(), _>(refusal.clone())
    });
    results.truncate(first);
    outcome
}

/// Use standalone argument validation before an invalid object can flush
/// the body. The draft is untouched, so the next item still sees its paths.
fn stage(
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &super::Options,
    index: usize,
    known: Option<&ItemResult>,
) -> Result<ItemResult> {
    let format = Some(FileFormat::Rtf);
    let mut reduced = None;
    let mut warnings = Vec::new();
    if let Some(confirmed) = known {
        let ItemResult::Applied(done) = confirmed else {
            return Ok(confirmed.clone());
        };
        if done.warnings.is_empty() {
            edit.flush_pending()?;
            return apply_item(format, edit, Verb::Add, item, options.unsupported, index)
                .map(ItemResult::Applied);
        }
        let mut next = item.clone();
        for warning in &done.warnings {
            next.props = next
                .props
                .as_ref()
                .and_then(|props| super::warnings::without_refused(format, props, warning));
        }
        reduced = Some(next);
        warnings = done.warnings.to_vec();
    }
    loop {
        let current = reduced.as_ref().unwrap_or(item);
        let super::BatchOp::Add { parent, node } = super::admit(Verb::Add, current, format)? else {
            unreachable!("add admission returned a different command");
        };
        if (options.mode == super::BatchMode::BestEffort
            || options.unsupported == Unsupported::Warn)
            && let Some(run) = edit.rtf_appends()
            && let Err(error) = run.check_body_add(&parent, &node)
        {
            if options.unsupported == Unsupported::Warn
                && let Some(props) = current.props.as_ref()
                && let Some(rest) = super::warnings::without_refused(format, props, &error)
            {
                warnings.push(error.with_item(index));
                reduced.get_or_insert_with(|| item.clone()).props = Some(rest);
                continue;
            }
            let error = error
                .with_warnings(warnings.into_boxed_slice())
                .with_item(index);
            if options.mode == super::BatchMode::BestEffort && !super::fatal(&error) {
                return Ok(ItemResult::Failed(error));
            }
            return Err(error);
        }
        let mut applied = if let Some(path) = edit.coalesce_add(parent, node, index)? {
            Applied {
                path: Some(Box::new(path)),
                changed: true,
                warnings: Box::default(),
                found: 0,
            }
        } else {
            edit.flush_pending()?;
            apply_item(format, edit, Verb::Add, current, Unsupported::Refuse, index)
                .map_err(|e| e.with_item(index))?
        };
        applied.warnings = warnings.into_boxed_slice();
        return Ok(ItemResult::Applied(applied));
    }
}

fn attempt(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
    known: &[(usize, ItemResult)],
) -> Result<()> {
    edit.isolated(|edit| {
        let mut previous = known.iter().peekable();
        for item in items {
            let index = results.len();
            let confirmed = previous.next_if(|(i, _)| *i == index).map(|(_, v)| v);
            results.push(stage(edit, item, options, index, confirmed)?);
        }
        Ok(())
    })?;
    Ok(())
}

/// Preserve every individually verified outcome while retrying the same
/// group. Only an unlocated failure or a full window needs a smaller prefix.
pub(super) fn publish(
    edit: &mut Edit,
    mut items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    results
        .try_reserve(items.len())
        .map_err(|source| super::TransactionError::Allocation { source })?;
    let mut width = items.len();
    let mut known = Vec::new();
    while let Some((item, tail)) = items.split_first() {
        let count = width.min(items.len());
        if count == 1 {
            single_add(edit, item, options, results)?;
            items = tail;
            width = 2;
        } else {
            let first = results.len();
            let group = &items[..count];
            if let Err(error) = attempt(edit, group, options, results, &known) {
                let at = results.len();
                results.truncate(first);
                if super::fatal(&error) && error.code() != Code::LimitExceeded {
                    return Err(error);
                }
                // A scalar argument was rejected during admission, or the
                // individual editor has already resolved the current item.
                if options.mode == super::BatchMode::Atomic
                    && at < first + count
                    && error.code() != Code::LimitExceeded
                    && (error.code() != Code::UnsupportedProperty
                        || options.unsupported == Unsupported::Refuse)
                    && (error.item() == Some(at)
                        || error.item().is_none() && error.code() == Code::InvalidValue)
                {
                    return Err(error.with_item(at));
                }
                if !super::fatal(&error)
                    && known.last().is_none_or(|(i, _)| *i < at)
                    && let Some(outcome) =
                        confirm(edit, group, options, results, &known, at, &error)
                {
                    known.push((at, outcome?));
                    continue;
                }
                width = count / 2;
                continue;
            }
            items = &items[count..];
            width = count.saturating_mul(2);
        }
        known.retain(|(i, _)| *i >= results.len());
    }
    Ok(())
}
