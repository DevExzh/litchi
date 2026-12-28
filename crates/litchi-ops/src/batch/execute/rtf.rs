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

/// On a fresh revision check the suspect command through ordinary dispatch.
/// Roll back its prefix too, so a skipped command does not cost the history
/// of every later paragraph. A failure publishing the prefix proves nothing
/// about this command.
fn confirm(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
    at: usize,
    refusal: &super::Error,
) -> Option<ItemResult> {
    let first = results.len();
    let item = items.get(at.checked_sub(first)?)?;
    let mut outcome = None;
    let _ = edit.isolated(|edit| {
        attempt(edit, &items[..at - first], results, None)?;
        single_add(edit, item, options, results)?;
        outcome = results.pop();
        Err::<(), _>(refusal.clone())
    });
    results.truncate(first);
    outcome
}

/// Try the whole window under one savepoint. A refusal, even one which
/// warning mode can skip, invalidates the editor and all its item reports.
fn attempt(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    results: &mut Vec<ItemResult>,
    retry: Option<(usize, ItemResult)>,
) -> Result<()> {
    let format = Some(FileFormat::Rtf);
    edit.isolated(|edit| {
        let mut retry = retry;
        for item in items {
            let index = results.len();
            let mut reduced;
            let mut skipped = Box::default();
            let mut item = item;
            if let Some((_, confirmed)) = retry.take_if(|(i, _)| *i == index) {
                match confirmed {
                    ItemResult::Failed(_) => {
                        results.push(confirmed);
                        continue;
                    },
                    ItemResult::Applied(done) => {
                        reduced = item.clone();
                        for warning in &done.warnings {
                            reduced.props = reduced.props.as_ref().and_then(|props| {
                                super::warnings::without_refused(format, props, warning)
                            });
                        }
                        item = &reduced;
                        skipped = done.warnings;
                    },
                }
            }
            let super::BatchOp::Add { parent, node } = super::admit(Verb::Add, item, format)?
            else {
                unreachable!("add admission returned a different command");
            };
            let mut applied = if let Some(path) = edit.coalesce_add(parent, node, index)? {
                Applied {
                    path: Some(Box::new(path)),
                    changed: true,
                    warnings: Box::default(),
                    found: 0,
                }
            } else {
                edit.flush_pending()?;
                apply_item(format, edit, Verb::Add, item, Unsupported::Refuse, index)?
            };
            applied.warnings = skipped;
            results.push(ItemResult::Applied(applied));
        }
        Ok(())
    })?;
    Ok(())
}

/// Publish a verified prefix, reducing the window on failure. Only the
/// individual editor decides which keys to skip or which command failed.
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
    while let Some((item, tail)) = items.split_first() {
        let count = width.min(items.len());
        if count > 1 {
            let first = results.len();
            let group = &items[..count];
            let mut result = attempt(edit, group, results, None);
            if let Err(ref error) = result
                && !super::fatal(error)
            {
                let at = results.len();
                results.truncate(first);
                if let Some(confirmed) = confirm(edit, group, options, results, at, error) {
                    result = attempt(edit, group, results, Some((at, confirmed)));
                }
            }
            match result {
                Ok(()) => {
                    items = &items[count..];
                    width = count.saturating_mul(2);
                },
                Err(e) => {
                    results.truncate(first);
                    if super::fatal(&e) && e.code() != Code::LimitExceeded {
                        return Err(e);
                    }
                    width = count / 2;
                },
            }
        } else {
            single_add(edit, item, options, results)?;
            items = tail;
            width = 2;
        }
    }
    Ok(())
}
