//! Apply ODP additions and consecutive slide settings in runs.
use super::{
    Applied, BatchItem, BatchOp, Edit, FileFormat, ItemResult, Options, Result, TransactionError,
    Verb, admit, apply_item, fatal,
};

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

fn note_paragraph(path: Option<&str>) -> bool {
    path.and_then(|p| p.strip_suffix(']')?.rsplit_once("/notes/paragraph["))
        .is_some_and(|(_, n)| n.bytes().all(|b| b.is_ascii_digit()))
}

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    if Verb::of(item) == Verb::Set {
        return note_paragraph(item.path.as_deref())
            || item.props.as_ref().is_some_and(|props| {
                props.len() == 1 && props.as_slice()[0].0.as_str() == "placeholderType"
                    || (1..=2).contains(&props.len())
                        && props
                            .iter()
                            .all(|(key, _)| matches!(key.as_str(), "layout" | "transition"))
            });
    }
    (matches!(
        item.kind.as_deref(),
        Some("shape" | "connector" | "group" | "comment" | "notes")
    ) || item.kind.as_deref() == Some("run") && note_paragraph(item.parent.as_deref()))
        && Verb::of(item) == Verb::Add
}

pub(super) fn adds<'i>(
    source: &mut Input<'_, 'i>,
    first: BatchItem<'i>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let limits = options.edit.semantic_limits_value();
    let mut items = vec![first];
    let mut left = limits.max_staged_bytes();
    while let Some((index, next)) = source.peek() {
        if *index >= limits.max_operations()
            || next.parent != items[0].parent
                && !(next.kind == items[0].kind
                    && matches!(next.kind.as_deref(), Some("notes" | "run")))
            || (next.kind.as_deref() == Some("group"))
                != (items[0].kind.as_deref() == Some("group"))
            || !candidate(next)
        {
            break;
        }
        let mut size = size_of::<BatchItem<'_>>();
        if let Some(props) = &next.props {
            for (key, v) in props.iter() {
                size = size
                    .saturating_add(key.as_str().len())
                    .saturating_add(v.as_text().map_or(0, str::len));
            }
        }
        let Some(rest) = left.checked_sub(size) else {
            break;
        };
        left = rest;
        items.push(source.next().expect("peeked item").1);
    }
    results
        .try_reserve(items.len())
        .map_err(|source| TransactionError::Allocation { source })?;
    apply(edit, &items, options, results)
}

fn apply(
    edit: &mut Edit,
    mut items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    while !items.is_empty() {
        let start = results.len();
        if items.len() > 1 {
            // Empty slides and unsupported properties use ordinary dispatch.
            // A publication failure rolls back this attempt before splitting.
            let grouped = edit.isolated(|tx| {
                for item in items {
                    if Verb::of(item) == Verb::Set {
                        let Ok((path, props)) = super::set_fields(item) else {
                            break;
                        };
                        let Ok(Some(changed)) = tx.coalesce_set(path, props, results.len()) else {
                            break;
                        };
                        results.push(ItemResult::Applied(Applied {
                            changed,
                            path: None,
                            found: 0,
                            warnings: Box::default(),
                        }));
                        continue;
                    }
                    let Ok(BatchOp::Add { parent, node }) =
                        admit(Verb::Add, item, Some(FileFormat::Odp))
                    else {
                        break;
                    };
                    let Some(path) = tx.coalesce_add(parent, node, results.len())? else {
                        break;
                    };
                    results.push(ItemResult::Applied(Applied {
                        changed: true,
                        path: Some(Box::new(path)),
                        found: 0,
                        warnings: Box::default(),
                    }));
                }
                // Only the page style planner knows which transitions were
                // unchanged. Collect its answers before isolation ends.
                tx.flush_pending()?;
                super::report_changes(tx, results);
                Ok(())
            });
            if grouped.is_err() {
                results.truncate(start);
                let (before, after) = items.split_at(items.len() / 2);
                apply(edit, before, options, results)?;
                items = after;
                continue;
            }
            items = &items[results.len() - start..];
        }
        let Some((item, rest)) = items.split_first() else {
            break;
        };
        let at = results.len();
        let outcome = apply_item(
            Some(FileFormat::Odp),
            edit,
            Verb::of(item),
            item,
            options.unsupported,
            at,
        );
        results.push(match outcome {
            Ok(applied) => ItemResult::Applied(applied),
            Err(e) if !fatal(&e) => ItemResult::Failed(e.with_item(at)),
            Err(e) => return Err(e.with_item(at)),
        });
        items = rest;
    }
    Ok(())
}
