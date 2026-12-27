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

/// A dump builds paragraphs before filling their runs. Share the same
/// publication as atomic replay so history does not retain every prefix.
/// On refusal, roll back the group and use normal per-item recovery.
pub(super) fn replay_adds(
    edit: &mut Edit,
    group: &[BatchItem<'_>],
    policy: Unsupported,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let format = Some(FileFormat::Rtf);
    let first = results.len();
    results
        .try_reserve(group.len())
        .map_err(|source| super::TransactionError::Allocation { source })?;
    let attempt = edit.isolated(|edit| {
        for item in group {
            let i = results.len();
            let super::BatchOp::Add { parent, node } = super::admit(Verb::Add, item, format)?
            else {
                unreachable!("add admission returned a different command");
            };
            let applied = if let Some(path) = edit.coalesce_add(parent, node, i)? {
                Applied {
                    path: Some(Box::new(path)),
                    changed: true,
                    warnings: Box::default(),
                    found: 0,
                }
            } else {
                apply_item(format, edit, Verb::Add, item, policy, i)?
            };
            results.push(ItemResult::Applied(applied));
        }
        Ok(())
    });
    if attempt.is_err() {
        results.truncate(first);
        for item in group {
            let i = results.len();
            results.push(match apply_item(format, edit, Verb::Add, item, policy, i) {
                Ok(applied) => ItemResult::Applied(applied),
                Err(e) if super::fatal(&e) => return Err(e.with_item(i)),
                Err(e) => ItemResult::Failed(e.with_item(i)),
            });
        }
    }
    Ok(())
}
