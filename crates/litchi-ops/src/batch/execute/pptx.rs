//! Keep structural commands in wire order until the native splice succeeds.
use super::{Applied, BatchItem, Edit, ItemResult, Result, Unsupported, Verb, apply_item};
use litchi_core::FileFormat;

pub(super) fn candidate(item: &BatchItem<'_>, verb: Verb) -> bool {
    Verb::of(item) == verb
        && match verb {
            Verb::Add => {
                item.kind.as_deref().is_some_and(|k| {
                    k.eq_ignore_ascii_case("shape")
                        || k.eq_ignore_ascii_case("textbox")
                        || crate::format::pptx::animation::kind(k)
                }) && !item.props.as_ref().is_some_and(|props| {
                    props
                        .iter()
                        .any(|(k, _)| crate::format::pptx::stacking::key(k.as_str()))
                })
            },
            Verb::Remove => item.path.is_some(),
            Verb::Set => item
                .path
                .as_deref()
                .is_some_and(|p| p.contains("/animation[")),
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
    let mut rest = group;
    if let Some(paths) = edit.pptx_shapes(group)? {
        rest = &group[paths.len()..];
        results.extend(paths.into_iter().map(|path| {
            ItemResult::Applied(Applied {
                path,
                changed: true,
                warnings: Box::default(),
                found: 0,
            })
        }));
    }
    if rest.is_empty() {
        return Ok(());
    }
    // Never infer an earlier refusal from the final topology. A later
    // removal could, for example, delete the connector that blocks it.
    // Try the first command alone before subdividing the rest.
    edit.flush_pending()?;
    let mut index = first + group.len() - rest.len();
    while let Some((item, tail)) = rest.split_first() {
        let applied = apply_item(Some(FileFormat::Pptx), edit, verb, item, unsupported, index)
            .map_err(|e| e.with_item(index))?;
        results.push(ItemResult::Applied(applied));
        index += 1;
        rest = tail;
        if rest.len() > litchi_pptx::MAX_SOURCE_BACKED_SLIDE_BATCH {
            let (left, right) = rest.split_at(rest.len() / 2);
            apply(edit, verb, left, unsupported, index, results)?;
            return apply(edit, verb, right, unsupported, index + left.len(), results);
        }
    }
    Ok(())
}
