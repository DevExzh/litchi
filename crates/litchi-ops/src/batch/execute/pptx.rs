//! Keep structural commands in wire order until the native splice succeeds.
use super::{Applied, BatchItem, Edit, ItemResult, Result, Unsupported, Verb, admit, apply_item};
use litchi_core::FileFormat;

pub(super) fn candidate(item: &BatchItem<'_>, verb: Verb) -> bool {
    Verb::of(item) == verb
        && match verb {
            Verb::Add => item.kind.as_deref().is_some_and(|k| {
                k.eq_ignore_ascii_case("shape") || k.eq_ignore_ascii_case("textbox")
            }),
            Verb::Remove => item.path.is_some(),
            _ => false,
        }
}

pub(super) fn apply(
    edit: &mut Edit,
    verb: Verb,
    group: &[BatchItem<'_>],
    unsupported: Unsupported,
    first: usize,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    if let Ok(ops) = group
        .iter()
        .map(|i| admit(verb, i))
        .collect::<Result<Vec<_>>>()
        && let Some(paths) = edit.pptx_shapes(&ops)?
    {
        results.extend(paths.into_iter().map(|path| {
            ItemResult::Applied(Applied {
                path,
                changed: true,
                warnings: Box::default(),
                found: 0,
            })
        }));
    } else if group.len() > litchi_pptx::MAX_SOURCE_BACKED_SLIDE_BATCH {
        // A source edit has a finite slide count. Smaller runs can also
        // publish the valid prefix of a batch before an unsupported item.
        let (left, right) = group.split_at(group.len() / 2);
        apply(edit, verb, left, unsupported, first, results)?;
        apply(edit, verb, right, unsupported, first + left.len(), results)?;
    } else {
        // Reuse ordinary dispatch for unsupported content and exact diagnostics.
        edit.flush_pending()?;
        for (offset, item) in group.iter().enumerate() {
            let index = first + offset;
            let applied = apply_item(Some(FileFormat::Pptx), edit, verb, item, unsupported, index)
                .map_err(|e| e.with_item(index))?;
            results.push(ItemResult::Applied(applied));
        }
    }
    Ok(())
}
