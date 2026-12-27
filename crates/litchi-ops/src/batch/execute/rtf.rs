//! RTF style, fill and script refusals can surface only when a joined
//! native edit is published. Keep that publication inside a savepoint so
//! warning mode can retry the refused assignment on its own.

use super::{
    Applied, BatchItem, Code, Edit, ItemResult, Result, Unsupported, Verb, apply_item, set_fields,
};
use litchi_core::FileFormat;

pub(super) fn candidate(item: &BatchItem<'_>, options: &super::Options, replay: bool) -> bool {
    if options.mode == super::BatchMode::BestEffort {
        return replay
            && options.edit.semantic_limits_value()
                == crate::transaction::SemanticLimits::default()
            && body_add(item);
    }
    options.unsupported == Unsupported::Warn
        && Verb::of(item) == Verb::Set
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

/// Body commands written by the RTF dump. A paragraph carries its own
/// alignment and runs or, for a compact dump, the text and list properties.
/// Anchored additions follow the body and share its published run map.
fn body_add(item: &BatchItem<'_>) -> bool {
    Verb::of(item) == Verb::Add
        && match item.kind.as_deref() {
            Some("paragraph") => {
                item.index.is_none()
                    && item.parent.as_deref() == Some("/body")
                    && item.props.as_ref().is_some_and(|p| {
                        p.get(crate::Key::wire("align")).is_some()
                            || p.get(crate::Key::wire("listStyle")).is_some()
                    })
            },
            Some("run") if item.index.is_some() => false,
            Some("run" | "comment" | "footnote" | "endnote" | "break") => item
                .parent
                .as_deref()
                .is_some_and(|s| s.starts_with("/body/p[")),
            _ => false,
        }
}

/// Keep the history of a large best-effort replay bounded. Only publish
/// when every command was admitted in order and validated on readback.
/// Otherwise roll back to the prior document and isolate each command.
pub(super) fn replay(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    results: &mut Vec<ItemResult>,
    unsupported: Unsupported,
) -> Result<()> {
    let first = results.len();
    let format = Some(FileFormat::Rtf);
    let attempted = edit.isolated(|edit| {
        for item in items {
            let super::BatchOp::Add { parent, node } = super::admit(Verb::Add, item, format)?
            else {
                unreachable!("add admission returned a different command")
            };
            let path = edit
                .coalesce_add(parent, node, results.len())?
                .ok_or_else(|| super::pending("RTF addition needs individual replay"))?;
            results.push(ItemResult::Applied(Applied {
                path: Some(Box::new(path)),
                changed: true,
                warnings: Box::default(),
                found: 0,
            }));
        }
        Ok(())
    });
    if attempted.is_err() {
        results.truncate(first);
        for item in items {
            let index = results.len();
            results.push(
                match apply_item(format, edit, Verb::Add, item, unsupported, index) {
                    Ok(applied) => ItemResult::Applied(applied),
                    Err(e) if super::fatal(&e) => return Err(e.with_item(index)),
                    Err(e) => ItemResult::Failed(e.with_item(index)),
                },
            );
        }
    }
    Ok(())
}
