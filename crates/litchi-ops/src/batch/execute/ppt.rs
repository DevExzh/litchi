//! Keep a bounded group of slide appends in one binary revision. If any
//! item cannot join, ordinary dispatch supplies its exact error or warning.
use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, Verb, admit, apply_item,
};
use litchi_core::FileFormat;

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    item.command.as_str() == "add"
        && item.kind.as_deref() == Some("slide")
        && item.parent.as_deref() == Some("/")
        && item.index.is_none()
        && item.before.is_none()
        && item.after.is_none()
        && item.props.as_ref().is_some_and(|props| {
            props.len() <= 4
                && props.iter().all(|(key, v)| {
                    matches!(key.as_str(), "name" | "layout" | "title" | "text")
                        && v.as_text().is_some_and(|s| s.len() <= 2 * 65_534)
                })
        })
}

pub(super) fn apply(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    first: usize,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    edit.flush_pending()?;
    let format = Some(FileFormat::Ppt);
    if items.len() > 1
        && items
            .iter()
            .all(|item| admit(Verb::Add, item, format).is_ok())
        && let Some(start) = edit.append_ppt_slides(items)?
    {
        for i in start..start + items.len() {
            results.push(ItemResult::Applied(Applied {
                path: Some(Box::new(crate::format::ppt::write::slide_path(i))),
                changed: true,
                warnings: Box::default(),
                found: 0,
            }));
        }
    } else {
        for (index, item) in (first..).zip(items) {
            match apply_item(format, edit, Verb::Add, item, options.unsupported, index) {
                Ok(applied) => results.push(ItemResult::Applied(applied)),
                Err(e) if options.mode == BatchMode::BestEffort && !super::fatal(&e) => {
                    results.push(ItemResult::Failed(e.with_item(index)));
                },
                Err(e) => return Err(e.with_item(index)),
            }
        }
    }
    Ok(())
}
