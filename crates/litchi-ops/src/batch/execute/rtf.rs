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

fn add(edit: &mut Edit, item: &BatchItem<'_>, i: usize, separate: &mut bool) -> Result<Applied> {
    let format = Some(FileFormat::Rtf);
    let super::BatchOp::Add { parent, node } = super::admit(Verb::Add, item, format)? else {
        unreachable!("add admission returned a different command");
    };
    if let Some(path) = edit.coalesce_add(parent, node, i)? {
        return Ok(Applied {
            path: Some(Box::new(path)),
            changed: true,
            warnings: Box::default(),
            found: 0,
        });
    }
    edit.flush_pending()?;
    *separate = true;
    apply_item(format, edit, Verb::Add, item, Unsupported::Refuse, i)
}

#[derive(Default)]
struct Recovery {
    failed: Option<super::Error>,
    warnings: Vec<super::Error>,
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

/// The table, its following paragraph and that paragraph's runs need one
/// body publication. Drop only rejected commands or keys, retaining their
/// original slots for results and for subsequent error attribution.
pub(super) fn replay_adds(
    edit: &mut Edit,
    group: &mut [BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let first = results.len();
    if let [item] = group {
        return single_add(edit, item, options, results);
    }
    let group_len = group.len();
    results
        .try_reserve(group_len)
        .map_err(|source| super::TransactionError::Allocation { source })?;
    let mut recovery = Vec::<Recovery>::new();
    loop {
        results.truncate(first);
        let mut retry = None;
        let attempt = edit.isolated(|edit| {
            for (n, item) in group.iter_mut().enumerate() {
                let i = first + n;
                if let Some(error) = recovery.get(n).and_then(|r| r.failed.as_ref()) {
                    results.push(ItemResult::Failed(error.clone()));
                    continue;
                }
                let mut separate = false;
                loop {
                    let error = match add(edit, item, i, &mut separate) {
                        Ok(mut applied) => {
                            if let Some(r) = recovery.get(n) {
                                applied.warnings = r.warnings.clone().into_boxed_slice();
                            }
                            results.push(ItemResult::Applied(applied));
                            break;
                        },
                        Err(e) if !separate && e.item().is_some() => return Err(e),
                        Err(e) => e.with_item(i),
                    };
                    recovery.resize_with(group_len, Recovery::default);
                    let r = &mut recovery[n];
                    if options.unsupported == Unsupported::Warn
                        && let Some(props) = &item.props
                        && let Some(rest) =
                            super::warnings::without_refused(Some(FileFormat::Rtf), props, &error)
                    {
                        item.props = Some(rest);
                        r.warnings.push(error.clone());
                    } else if options.mode == super::BatchMode::Atomic || super::fatal(&error) {
                        return Err(
                            error.with_warnings(std::mem::take(&mut r.warnings).into_boxed_slice())
                        );
                    } else {
                        r.failed = Some(
                            error
                                .clone()
                                .with_warnings(std::mem::take(&mut r.warnings).into_boxed_slice()),
                        );
                    }
                    // A standalone command has flushed the prefix already.
                    // Rejoin it before trying any dependent additions.
                    retry = Some(error.clone());
                    if separate || r.failed.is_none() {
                        return Err(error);
                    }
                    if r.failed.is_some() {
                        break;
                    }
                }
            }
            // Discard any resources allocated while planning rejected items.
            // All staging errors in this pass share the same restart.
            retry.clone().map_or(Ok(()), Err)
        });
        if retry.is_some() {
            continue;
        }
        let Err(error) = attempt else { return Ok(()) };
        if options.mode == super::BatchMode::Atomic || super::fatal(&error) {
            return Err(error);
        }
        // A deferred refusal can carry the first item's index for a whole
        // native edit. Locate the first failing prefix without committing
        // its preceding tables and paragraphs separately.
        recovery.resize_with(group_len, Recovery::default);
        let mut low = 0;
        let mut high = group_len;
        while high - low > 1 {
            let mid = low + (high - low) / 2;
            let mut valid = false;
            let _ = edit.isolated(|edit| {
                for (n, item) in group[..mid].iter().enumerate() {
                    if recovery[n].failed.is_none() {
                        add(edit, item, first + n, &mut false)?;
                    }
                }
                edit.flush_pending()?;
                valid = true;
                Err::<(), _>(error.clone())
            });
            if valid {
                low = mid;
            } else {
                high = mid;
            }
        }
        let r = &mut recovery[low];
        let warnings = std::mem::take(&mut r.warnings).into_boxed_slice();
        r.failed = Some(error.with_item(first + low).with_warnings(warnings));
    }
}
