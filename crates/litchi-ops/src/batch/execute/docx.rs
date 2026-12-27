//! The lists of a DOCX dump: added together, and apart from those that the
//! document has already.
use std::collections::HashMap;

use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, Verb, apply_item,
    fatal, fields,
};
use crate::format::docx::ListAdd;
use crate::props::PropValue;

/// The new identifiers of the lists whose own were in use.
#[derive(Default)]
pub(super) struct Lists {
    ids: HashMap<i64, i64>,
    occupied: bool,
}

const DEFINITION: &str = "/numbering/abstractNum[@id=";

/// An `add` under `/numbering`, in the form that a dump gives it.
fn list_add<'a>(item: &'a BatchItem<'_>) -> Option<ListAdd<'a>> {
    let parent = item.parent.as_deref()?;
    if Verb::of(item) != Verb::Add || !parent.starts_with("/numbering") {
        return None;
    }
    fields(item, &["parent", "type", "props"]).ok()?;
    let props = item.props.as_ref()?;
    if let Some(definition) = parent.strip_prefix(DEFINITION) {
        let id = definition.strip_suffix(']')?.parse().ok()?;
        return (item.kind.as_deref() == Some("level")).then_some(ListAdd::Level(id, props));
    }
    match (parent, item.kind.as_deref()?) {
        ("/numbering", "abstractNum") => Some(ListAdd::Definition(props)),
        ("/numbering", "num") => Some(ListAdd::Instance(props)),
        _ => None,
    }
}

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    list_add(item).is_some()
}

impl Lists {
    // Only the ordinary commands emitted before the final story item may
    // precede it. A staged story, section edit or second import is not a
    // template, even if the original file was blank.
    pub(super) fn observe(&mut self, item: &BatchItem<'_>) {
        let path = item.path.as_deref().unwrap_or_default();
        let parent = item.parent.as_deref().unwrap_or_default();
        self.occupied |= !match item.command.as_str() {
            "add" => {
                matches!(
                    (parent, item.kind.as_deref()),
                    ("/styles", Some("style")) | ("/body", Some("paragraph" | "table"))
                ) || parent.starts_with("/body/")
                    && matches!(
                        item.kind.as_deref(),
                        Some("run" | "paragraph" | "tab" | "break")
                    )
            },
            "set" => {
                path.starts_with("/body/")
                    || path.starts_with("/styles/")
                    || path == "/"
                        && item.props.as_ref().is_some_and(|p| {
                            p.iter().all(|(k, _)| k.as_str() == "evenAndOddHeaders")
                        })
            },
            "remove" => path.starts_with("/body/tbl["),
            _ => false,
        };
    }

    /// Name the lists of this batch as they are named in the document.
    pub(super) fn rename(&self, item: &mut BatchItem<'_>) {
        let Some(props) = item.props.as_mut().filter(|_| !self.ids.is_empty()) else {
            return;
        };
        props.retain(&mut |key, value| {
            if key == "numId" {
                let id = match &*value {
                    PropValue::Int(id) => Some(*id),
                    text => text.as_text().and_then(|id| id.trim().parse().ok()),
                };
                if let Some(id) = id.and_then(|id| self.ids.get(&id)) {
                    *value = PropValue::Int(*id);
                }
            }
            true
        });
    }

    #[inline(never)]
    pub(super) fn apply(
        &mut self,
        edit: &mut Edit,
        items: &[BatchItem<'_>],
        options: &Options,
        results: &mut Vec<ItemResult>,
    ) -> Result<()> {
        let group: Vec<_> = items.iter().filter_map(list_add).collect();
        if group.len() == items.len()
            && let Some((paths, renamed)) = edit.docx_lists(&group)?
        {
            self.ids.extend(renamed);
            results.extend(paths.into_iter().map(|path| {
                ItemResult::Applied(Applied {
                    path: Some(Box::new(path)),
                    changed: true,
                    warnings: Box::default(),
                    found: 0,
                })
            }));
            return Ok(());
        }
        for item in items {
            let index = results.len();
            let format = Some(FileFormat::Docx);
            let applied = apply_item(format, edit, Verb::Add, item, options.unsupported, index);
            results.push(match applied.map_err(|error| error.with_item(index)) {
                Ok(applied) => ItemResult::Applied(applied),
                Err(error) if options.mode == BatchMode::Atomic || fatal(&error) => {
                    return Err(error);
                },
                Err(error) => ItemResult::Failed(error),
            });
        }
        Ok(())
    }
}

/// The self-contained XML stories of a v2 dump need a blank DOCX as
/// their starting point. They never replace a user's existing stories.
pub(super) fn stories(
    original: &crate::format::docx::Docx,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    lists: &mut Lists,
) -> Result<Applied> {
    if std::mem::replace(&mut lists.occupied, true) {
        return Err(super::pending(
            "DOCX stories can only follow ordinary dump items, once",
        ));
    }
    fields(item, &["path", "type", "props"])?;
    if item.path.as_deref() != Some("/") || !original.blank_body()? {
        return Err(super::pending(
            "DOCX story import requires a blank document",
        ));
    }
    let props = item
        .props
        .as_ref()
        .ok_or_else(|| super::missing("missing Word stories"))?;
    let (_, changed) = edit.isolated(|edit| edit.docx_stories(props, &lists.ids))?;
    Ok(Applied {
        path: None,
        changed,
        warnings: Box::default(),
        found: 0,
    })
}
