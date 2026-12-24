//! Consecutive direct DOC settings keep one pair of history endpoints.

use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, TargetArg,
    TransactionError, Verb, apply_item, fatal, set_fields,
};
use litchi_core::selector::Predicate;

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    item.path
        .as_deref()
        .is_some_and(|s| s == "/" || s.starts_with("/section["))
        && Verb::of(item) == Verb::Set
}

impl BatchItem<'_> {
    pub(crate) fn doc_assignment(&self) -> Option<(Option<usize>, &crate::Props<'_>)> {
        let (path, props) = set_fields(self).ok()?;
        if crate::find::requested(props) {
            return None;
        }
        if path == "/" {
            return Some((None, props));
        }
        let target = TargetArg::parse(path).ok()?;
        let [step] = target.path()?.path().steps() else {
            return None;
        };
        let [Predicate::Index(i)] = step.predicates() else {
            return None;
        };
        Some((Some(i.get()), props))
    }
}

#[inline(never)]
pub(super) fn apply(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    results.try_reserve(items.len()).map_err(|source| {
        crate::Error::from(TransactionError::Allocation { source }).with_item(results.len())
    })?;
    let mut rest = items;
    let mut retry = false;
    while !rest.is_empty() {
        if !retry && rest.len() > 1 {
            let before = results.len();
            let count = edit.doc_settings(rest, &mut |changed| {
                results.push(ItemResult::Applied(Applied {
                    changed,
                    path: None,
                    warnings: Box::default(),
                    found: 0,
                }))
            });
            if let Some(count) = count {
                rest = &rest[count..];
            } else {
                // The group failed at publication. Diagnose it once in
                // wire order without repeatedly staging a failing suffix.
                results.truncate(before);
                retry = true;
            }
        }
        // A refused assignment closes the prefix. The normal dispatcher
        // handles warning mode and best-effort isolation for this item.
        let Some((item, tail)) = rest.split_first() else {
            break;
        };
        let index = results.len();
        let result = apply_item(
            Some(FileFormat::Doc),
            edit,
            Verb::Set,
            item,
            options.unsupported,
            index,
        )
        .map_err(|e| e.with_item(index));
        results.push(match result {
            Ok(applied) => ItemResult::Applied(applied),
            Err(e) if options.mode == BatchMode::Atomic || fatal(&e) => return Err(e),
            Err(e) => ItemResult::Failed(e),
        });
        rest = tail;
    }
    Ok(())
}
