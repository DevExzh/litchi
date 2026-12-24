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
    while !rest.is_empty() {
        // Failed admissions close a run. Retry that command through the
        // ordinary warning/savepoint path with its original wire index.
        let count = if rest.len() < 2 {
            Some(0)
        } else {
            edit.doc_settings(rest).map(|changes| {
                let count = changes.len();
                for changed in changes {
                    results.push(ItemResult::Applied(Applied {
                        path: None,
                        changed,
                        warnings: Box::default(),
                        found: 0,
                    }));
                }
                count
            })
        };
        rest = &rest[count.unwrap_or(0)..];
        // A failed publication is still private. Diagnose it once, in
        // order, without repeatedly attempting the same failing suffix.
        let singles = if count.is_none() {
            rest.len()
        } else {
            rest.len().min(1)
        };
        for item in &rest[..singles] {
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
        }
        rest = &rest[singles..];
    }
    Ok(())
}
