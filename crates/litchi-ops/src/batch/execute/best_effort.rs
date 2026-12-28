//! Publish compatible commands together. A retry always starts at the
//! preceding successful revision and re-resolves paths in wire order.

use super::{
    Applied, BatchItem, BatchOp, Edit, File, FileFormat, ItemResult, Options, Result,
    TransactionError, Verb, admit, apply_item, fatal, report_changes,
};

pub(super) fn starts(file: &File, _edit: &Edit, item: &BatchItem<'_>) -> bool {
    // Standalone paragraph formatting gains nothing from a second savepoint.
    // Only a dump on the blank template needs to fold its trailing settings.
    #[cfg(feature = "doc")]
    if matches!(file, File::Doc(_)) && !_edit.doc_replay && Verb::of(item) != Verb::Add {
        return false;
    }
    candidate(file, item)
}

pub(super) fn candidate(file: &File, item: &BatchItem<'_>) -> bool {
    match file {
        #[cfg(feature = "pptx")]
        File::Pptx(_) => {
            Verb::of(item) == Verb::Set
                && item.path.as_deref().is_none_or(|path| {
                    path.trim().is_empty()
                        || path.starts_with("/slide[") && !path.contains("/animation[")
                })
        },
        #[cfg(feature = "doc")]
        File::Doc(_) => {
            // Formatting between appends shares their history budget during
            // replay. Text replacements need the ordinary per-command saves.
            if Verb::of(item) == Verb::Set {
                return item
                    .path
                    .as_deref()
                    .is_some_and(|p| p.starts_with("/body/p["))
                    && item.props.as_ref().is_some_and(|props| {
                        !crate::find::requested(props)
                            && !props.iter().any(|(k, _)| k.eq_ignore_ascii_case("text"))
                    });
            }
            Verb::of(item) == Verb::Add
                && item.kind.as_deref().is_none_or(|k| {
                    k.eq_ignore_ascii_case("paragraph") || k.eq_ignore_ascii_case("p")
                })
                && item
                    .parent
                    .as_deref()
                    .or(item.path.as_deref())
                    .is_none_or(|p| p.trim().is_empty() || p == "/body")
        },
        _ => false,
    }
}

fn single(
    format: FileFormat,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    let result = apply_item(
        Some(format),
        edit,
        Verb::of(item),
        item,
        options.unsupported,
        index,
    );
    results.push(match result {
        Ok(done) => ItemResult::Applied(done),
        Err(e) if fatal(&e) => return Err(e.with_item(index)),
        Err(e) => ItemResult::Failed(e.with_item(index)),
    });
    Ok(())
}

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

pub(super) fn direct<'i>(
    file: &File,
    edit: &mut Edit,
    first: BatchItem<'i>,
    input: &mut Input<'_, 'i>,
    options: &Options,
    results: &mut Vec<ItemResult>,
    #[cfg(feature = "doc")] compact_doc: &mut bool,
) -> Result<()> {
    let limits = options.edit.semantic_limits_value();
    // DOC keeps commands for a second, compact attempt only when the
    // ordinary saves run out of history. Bound the live retry buffer
    // independently of both the caller's limits and the document size.
    let (count, mut budget) = if file.format() == Some(FileFormat::Doc) {
        (256, limits.max_staged_bytes().min(1 << 20))
    } else {
        (usize::MAX, limits.max_staged_bytes())
    };
    let formatting = file.format() == Some(FileFormat::Doc) && Verb::of(&first) == Verb::Set;
    let mut items = vec![first];
    if super::buffer::fits(&items[0], &mut budget) {
        while let Some((_, item)) = input.next_if(|(n, next)| {
            items.len() < count
                && *n < limits.max_operations()
                && (!formatting || Verb::of(next) == Verb::Set)
                && candidate(file, next)
                && super::buffer::fits(next, &mut budget)
        }) {
            items.push(item);
        }
    }
    results
        .try_reserve(items.len())
        .map_err(|source| TransactionError::Allocation { source })?;
    let format = file.format().expect("a batch candidate has a format");
    #[cfg(feature = "doc")]
    if formatting {
        return edit.doc_replay_formatting(&items, |edit, item| {
            single(format, edit, item, options, results)
        });
    }
    #[cfg(feature = "doc")]
    if format == FileFormat::Doc && !*compact_doc {
        // A binary Word save appends records to the compound file. Preserve
        // that physical layout wherever the individual saves fit. Only a
        // batch without a publishable result needs the compact native edit.
        let first = results.len();
        let attempt = edit.doc_history(|edit| {
            for item in &items {
                single(format, edit, item, options, results)?;
            }
            Ok(())
        });
        match attempt {
            Err(e) if !fatal(&e) || e.code() == crate::Code::LimitExceeded => {
                // After history overflow the batch has no ordinary saved
                // layout to preserve. Later blocks can go straight to staging.
                *compact_doc = e.code() == crate::Code::LimitExceeded;
                results.truncate(first)
            },
            other => return other,
        }
    }
    publish(
        format,
        edit,
        &items,
        options,
        results,
        Vec::new(),
        &mut |edit, items, results| {
            edit.isolated(|edit| {
                for item in items {
                    stage(format, edit, item, options, results)?;
                }
                edit.flush_pending()?;
                report_changes(edit, results);
                Ok(())
            })?;
            Ok(items.len())
        },
    )
}

fn stage(
    format: FileFormat,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    let joined = match admit(Verb::of(item), item, Some(format)) {
        Err(error) if !fatal(&error) => {
            results.push(ItemResult::Failed(
                super::warnings::wire_error(item, error).with_item(index),
            ));
            return Ok(());
        },
        #[cfg(feature = "pptx")]
        Ok(BatchOp::Set { target, props })
            if format == FileFormat::Pptx && !crate::find::requested(&props) =>
        {
            match edit.plan_pptx(&target, &props) {
                Ok(Some(plan)) => edit
                    .stage_pptx(plan, &target, &props, index)?
                    .map(|changed| (changed, None)),
                // Planning reads the target without staging a mutation.
                Err(error)
                    if !fatal(&error)
                        && (options.unsupported == super::Unsupported::Refuse
                            || error.code() != crate::Code::UnsupportedProperty
                                && super::style_warning(item, Some(format), &error).is_none()) =>
                {
                    results.push(ItemResult::Failed(
                        super::warnings::wire_error(item, error).with_item(index),
                    ));
                    return Ok(());
                },
                _ => None,
            }
        },
        #[cfg(feature = "doc")]
        Ok(BatchOp::Set { props, .. }) if format == FileFormat::Doc => edit
            .coalesce_set(item.path.as_deref().expect("admitted set"), &props, index)?
            .map(|changed| (changed, None)),
        #[cfg(feature = "doc")]
        Ok(BatchOp::Add { parent, node }) => {
            if let Err(error) = node.check_doc_append()
                && !fatal(&error)
                && (options.unsupported == super::Unsupported::Refuse
                    || error.code() != crate::Code::UnsupportedProperty)
            {
                results.push(ItemResult::Failed(
                    super::warnings::wire_error(item, error).with_item(index),
                ));
                return Ok(());
            }
            edit.coalesce_add(parent, node, index)?
                .map(|path| (true, Some(Box::new(path))))
        },
        _ => None,
    };
    if let Some((changed, path)) = joined {
        results.push(ItemResult::Applied(Applied {
            path,
            changed,
            warnings: Box::default(),
            found: 0,
        }));
        return Ok(());
    }
    edit.flush_pending()?;
    single(format, edit, item, options, results)
}

#[cfg(feature = "pptx")]
pub(super) fn shapes(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
    refused: Vec<crate::Error>,
) -> Result<()> {
    publish(
        FileFormat::Pptx,
        edit,
        items,
        options,
        results,
        refused,
        &mut |edit, items, results| {
            let first = results.len();
            if super::pptx::publish(edit, items, results)? == 0
                && Verb::of(&items[0]) == Verb::Remove
            {
                edit.missing_pptx_removals(items, &mut |error| {
                    results.push(ItemResult::Failed(error.with_item(results.len())));
                });
            }
            Ok(results.len() - first)
        },
    )
}

type Attempt<'a> =
    dyn FnMut(&mut Edit, &[BatchItem<'_>], &mut Vec<ItemResult>) -> Result<usize> + 'a;

/// The native attempt publishes a prefix or leaves the document unchanged.
/// Discard speculative item reports on failure. Singleton commands always use
/// normal dispatch, including the warning policy and the fatal error check.
fn publish(
    format: FileFormat,
    edit: &mut Edit,
    mut items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
    refused: Vec<crate::Error>,
    attempt: &mut Attempt<'_>,
) -> Result<()> {
    // Only the native structural splice excludes preflight failures. Put
    // them back before dispatching any singleton so warnings and errors
    // always use the original wire index.
    let gaps = !refused.is_empty();
    let mut refused = refused.into_iter().peekable();
    let mut fill = |results: &mut Vec<ItemResult>| {
        while let Some(error) = refused.next_if(|e| e.item() == Some(results.len())) {
            results.push(ItemResult::Failed(error));
        }
    };
    fill(results);
    // Halve a declined attempt. After repeated refusals, require a pair
    // of successes before growing the window again. A bad item every
    // other command then costs one ordinary dispatch, without rescanning
    // the remaining suffix.
    let mut width = items.len();
    let mut good = 0;
    while let Some((item, tail)) = items.split_first() {
        let count = width.min(items.len());
        if count >= 2 {
            let first = results.len();
            match attempt(edit, &items[..count], results) {
                Ok(n) if n > 0 => {
                    if gaps {
                        for result in results.split_off(first) {
                            results.push(result);
                            fill(results);
                        }
                    }
                    items = &items[n..];
                    if n == count {
                        width = count.saturating_mul(2);
                    } else {
                        // A structural edit may fill the source slide cache.
                        // Once the boundary item has run, the entire suffix
                        // is eligible on the new revision.
                        single(format, edit, &items[0], options, results)?;
                        items = &items[1..];
                        fill(results);
                        width = items.len();
                    }
                    good = 0;
                    continue;
                },
                Err(e) if fatal(&e) && e.code() != crate::Code::LimitExceeded => return Err(e),
                refused => {
                    results.truncate(first);
                    let prefix = refused
                        .err()
                        .and_then(|e| e.item())
                        .and_then(|i| i.checked_sub(first));
                    width = prefix.unwrap_or(count / 2).clamp(1, count / 2);
                    good = 0;
                    continue;
                },
            }
        }
        single(format, edit, item, options, results)?;
        items = tail;
        let applied = matches!(results.last(), Some(ItemResult::Applied(_)));
        fill(results);
        if applied {
            good += 1;
            if good >= 2 {
                width = 2;
            }
        } else {
            good = 0;
        }
    }
    Ok(())
}
