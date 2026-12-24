//! Put consecutive slide appends in one binary revision. Each revision
//! repeats the slide list, so one revision per slide would fill the history
//! with a few hundred slides. An item that cannot join takes the ordinary
//! path, which supplies its exact error or warning.
use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, Verb, admit, apply_item,
};
use crate::format::ppt::write::add_slide::{GROUP, GROUP_TEXT, Refused};
use litchi_core::FileFormat;

/// The bytes of text of an item that can join a group.
fn joins(item: &BatchItem<'_>) -> Option<usize> {
    if item.command.as_str() != "add"
        || item.kind.as_deref() != Some("slide")
        || item.parent.as_deref() != Some("/")
        || item.index.is_some()
        || item.before.is_some()
        || item.after.is_some()
    {
        return None;
    }
    item.props
        .iter()
        .flat_map(|p| p.iter())
        .try_fold(0, |size, (key, value)| {
            let text = value.as_text()?;
            matches!(key.as_str(), "name" | "layout" | "title" | "text").then(|| size + text.len())
        })
}

/// Collects the items of the next group.
pub(super) struct Group<'a> {
    items: Vec<BatchItem<'a>>,
    text: usize,
}

impl<'a> Group<'a> {
    pub(super) fn start(item: BatchItem<'a>) -> std::result::Result<Self, BatchItem<'a>> {
        match joins(&item) {
            Some(text) => Ok(Self {
                items: vec![item],
                text,
            }),
            None => Err(item),
        }
    }

    /// Whether the item joins. The caller then pushes it.
    pub(super) fn admits(&mut self, item: &BatchItem<'_>) -> bool {
        match joins(item) {
            Some(text) if self.items.len() < GROUP && self.text + text <= GROUP_TEXT => {
                self.text += text;
                true
            },
            _ => false,
        }
    }

    pub(super) fn push(&mut self, item: BatchItem<'a>) {
        self.items.push(item);
    }

    pub(super) fn apply(
        &self,
        edit: &mut Edit,
        options: &Options,
        first: usize,
        results: &mut Vec<ItemResult>,
    ) -> Result<()> {
        edit.flush_pending()?;
        let format = Some(FileFormat::Ppt);
        let items = self.items.as_slice();
        let mut at = 0;
        let mut end = items.len();
        // A file that refuses every slide is not asked again for groups.
        let mut grouped = edit.groups_ppt_slides();
        let mut refused = false;
        while at < items.len() {
            let run = &items[at..end];
            if grouped && run.len() > 1 {
                let bad = run
                    .iter()
                    .position(|item| admit(Verb::Add, item, format).is_err());
                let added = match bad {
                    Some(bad) => Err(Refused::Item(bad)),
                    None => edit.append_ppt_slides(run)?,
                };
                match added {
                    Ok(start) => {
                        results.extend((start..start + run.len()).map(|i| {
                            ItemResult::Applied(Applied {
                                path: Some(Box::new(crate::format::ppt::write::slide_path(i))),
                                changed: true,
                                warnings: Box::default(),
                                found: 0,
                            })
                        }));
                        at = end;
                        end = items.len();
                    },
                    // First the slides in front of it, then this one alone.
                    Err(Refused::Item(bad)) => end = at + bad.max(1),
                    Err(Refused::Group) => {
                        refused = true;
                        end = at + run.len() / 2;
                    },
                }
                continue;
            }
            let index = first + at;
            match apply_item(
                format,
                edit,
                Verb::Add,
                &items[at],
                options.unsupported,
                index,
            ) {
                Ok(applied) => results.push(ItemResult::Applied(applied)),
                Err(e) if options.mode == BatchMode::BestEffort && !super::fatal(&e) => {
                    grouped &= !refused;
                    results.push(ItemResult::Failed(e.with_item(index)));
                },
                Err(e) => return Err(e.with_item(index)),
            }
            refused = false;
            at += 1;
            if end <= at {
                end = items.len();
            }
        }
        Ok(())
    }
}
