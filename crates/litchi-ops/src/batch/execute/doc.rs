//! Consecutive direct DOC settings keep one pair of history endpoints.

use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, TargetArg,
    TransactionError, Unsupported, Verb, apply_item, fatal, set_fields, warnings::without_refused,
};
use litchi_core::selector::Predicate;

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    match Verb::of(item) {
        Verb::Set => item
            .path
            .as_deref()
            .is_some_and(|s| s == "/" || s.starts_with("/section[") || s.starts_with("/styles/")),
        Verb::Remove => item
            .path
            .as_deref()
            .is_some_and(|s| s.starts_with("/styles/")),
        Verb::Add => {
            item.parent.as_deref() == Some("/styles") && item.kind.as_deref() == Some("style")
        },
        _ => false,
    }
}

/// One command on the stylesheet, with the id of the style it names.
pub(crate) enum StyleChange<'a> {
    Add(&'a crate::Props<'a>),
    Set(&'a str, &'a crate::Props<'a>),
    Remove(&'a str),
}

/// The remaining properties after the one a refusal names, in warning mode.
pub(crate) type Skip = for<'a> fn(&crate::Props<'a>, &crate::Error) -> Option<crate::Props<'a>>;

impl BatchItem<'_> {
    pub(crate) fn doc_style_change(&self) -> Option<StyleChange<'_>> {
        fn id(path: &str) -> Option<&str> {
            path.strip_prefix("/styles/")
                .filter(|id| !id.is_empty() && id.chars().all(|c| c.is_alphanumeric() || c == '_'))
        }
        Some(match Verb::of(self) {
            Verb::Add => {
                super::fields(self, &["parent", "type", "props"]).ok()?;
                StyleChange::Add(self.props.as_ref()?)
            },
            Verb::Remove => StyleChange::Remove(id(super::remove_fields(self).ok()?)?),
            _ => {
                let (path, props) = set_fields(self).ok()?;
                if crate::find::requested(props) {
                    return None;
                }
                StyleChange::Set(id(path)?, props)
            },
        })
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
            let skip: Option<Skip> = (options.unsupported == Unsupported::Warn)
                .then_some(|props, error| without_refused(Some(FileFormat::Doc), props, error));
            let count = edit.doc_settings(rest, skip, &mut |changed, path, warnings| {
                let index = results.len();
                results.push(ItemResult::Applied(Applied {
                    changed,
                    path: path.map(Box::new),
                    warnings: warnings.into_iter().map(|e| e.with_item(index)).collect(),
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
