//! Publish compatible commands together. A retry always starts at the
//! preceding successful revision and re-resolves paths in wire order.

use super::{
    Applied, BatchItem, BatchOp, Edit, File, FileFormat, ItemResult, Options, Result,
    TransactionError, Verb, admit, apply_item, fatal, report_changes,
};

pub(super) fn candidate(file: &File, item: &BatchItem<'_>) -> bool {
    match file {
        #[cfg(feature = "pptx")]
        File::Pptx(_) => Verb::of(item) == Verb::Set && !super::pptx::candidate(item, Verb::Set),
        #[cfg(feature = "doc")]
        File::Doc(_) => match Verb::of(item) {
            Verb::Add => {
                item.kind.as_deref().is_some_and(|k| {
                    k.eq_ignore_ascii_case("paragraph") || k.eq_ignore_ascii_case("p")
                }) && item.parent.as_deref().or(item.path.as_deref()) == Some("/body")
            },
            Verb::Set => item
                .path
                .as_deref()
                .is_some_and(|p| p.starts_with("/body/p[")),
            _ => false,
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

pub(super) fn direct(
    file: &File,
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let format = file.format().expect("a batch candidate has a format");
    #[cfg(feature = "doc")]
    if format == FileFormat::Doc {
        // A binary Word save appends records to the compound file. Preserve
        // that physical layout wherever the individual saves fit. Only a
        // batch without a publishable result needs the compact native edit.
        let first = results.len();
        let attempt = edit.doc_history(|edit| {
            for item in items {
                single(format, edit, item, options, results)?;
            }
            Ok(())
        });
        match attempt {
            Err(e) if e.code() == crate::Code::LimitExceeded => results.truncate(first),
            other => return other,
        }
    }
    publish(
        format,
        edit,
        items,
        options,
        results,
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
    let mut path = None;
    let changed = match admit(Verb::of(item), item, Some(format)) {
        Err(error) if !fatal(&error) => {
            results.push(ItemResult::Failed(error.with_item(index)));
            return Ok(());
        },
        #[cfg(feature = "pptx")]
        Ok(BatchOp::Set { target, props })
            if format == FileFormat::Pptx && !crate::find::requested(&props) =>
        {
            match edit.plan_pptx(&target, &props) {
                Ok(Some(plan)) => edit.stage_pptx(plan, &target, &props, index)?,
                // Planning reads the target without staging a mutation.
                Err(error)
                    if !fatal(&error) && options.unsupported == super::Unsupported::Refuse =>
                {
                    results.push(ItemResult::Failed(error.with_item(index)));
                    return Ok(());
                },
                _ => None,
            }
        },
        #[cfg(feature = "doc")]
        Ok(BatchOp::Set { props, .. }) if format == FileFormat::Doc => {
            edit.coalesce_set(item.path.as_deref().expect("admitted set"), &props, index)?
        },
        #[cfg(feature = "doc")]
        Ok(BatchOp::Add { parent, node }) => {
            path = edit.coalesce_add(parent, node, index)?.map(Box::new);
            path.as_ref().map(|_| true)
        },
        _ => None,
    };
    if let Some(changed) = changed {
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
) -> Result<()> {
    publish(
        FileFormat::Pptx,
        edit,
        items,
        options,
        results,
        &mut super::pptx::publish,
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
    attempt: &mut Attempt<'_>,
) -> Result<()> {
    results
        .try_reserve(items.len())
        .map_err(|source| TransactionError::Allocation { source })?;
    while let Some((item, tail)) = items.split_first() {
        if !tail.is_empty() {
            let first = results.len();
            let count = attempt(edit, items, results).unwrap_or(0);
            if count > 0 {
                items = &items[count..];
                continue;
            }
            results.truncate(first);
            let (left, right) = items.split_at(items.len() / 2);
            publish(format, edit, left, options, results, attempt)?;
            items = right;
        } else {
            single(format, edit, item, options, results)?;
            break;
        }
    }
    Ok(())
}
