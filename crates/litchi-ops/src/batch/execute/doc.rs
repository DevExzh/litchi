//! Consecutive direct DOC settings keep one pair of history endpoints.

use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, TargetArg,
    TransactionError, Verb, apply_item, fatal, set_fields,
};
use litchi_core::selector::Predicate;

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    match Verb::of(item) {
        Verb::Set => item
            .path
            .as_deref()
            .is_some_and(|s| s == "/" || s.starts_with("/section[") || s.starts_with("/styles/")),
        Verb::Add => {
            item.parent.as_deref() == Some("/styles") && item.kind.as_deref() == Some("style")
        },
        _ => false,
    }
}

impl BatchItem<'_> {
    pub(crate) fn doc_style_assignment(&self) -> Option<(Option<&str>, &crate::Props<'_>)> {
        if Verb::of(self) == Verb::Add {
            super::fields(self, &["parent", "type", "props"]).ok()?;
            return Some((None, self.props.as_ref()?));
        }
        let (path, props) = set_fields(self).ok()?;
        let id = path.strip_prefix("/styles/")?;
        if id.is_empty()
            || !id.chars().all(|c| c.is_alphanumeric() || c == '_')
            || crate::find::requested(props)
        {
            return None;
        }
        Some((Some(id), props))
    }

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
            let count = edit.doc_settings(rest, &mut |changed, path| {
                results.push(ItemResult::Applied(Applied {
                    changed,
                    path: path.map(Box::new),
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
            Verb::of(item),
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
