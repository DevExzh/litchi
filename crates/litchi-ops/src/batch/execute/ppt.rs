//! Put consecutive appends of slides, or of shapes and connectors, in one binary
//! revision. Each revision repeats the slide list, so one revision per item
//! would fill the history with a few hundred of them. An item that cannot
//! join takes the ordinary path, which supplies its exact error or warning.
use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, Verb, admit, apply_item,
};
use crate::format::ppt::write::{
    add_shape::{DRAWINGS, is_connector},
    add_slide::{Append, GROUP, GROUP_TEXT, Refused},
};
use litchi_core::FileFormat;

/// The group of an item and its bytes of text.
fn joins(item: &BatchItem<'_>) -> Option<(Append, usize)> {
    if item.command.as_str() != "add"
        || item.index.is_some()
        || item.before.is_some()
        || item.after.is_some()
        || item.from.is_some()
    {
        return None;
    }
    let kind = item.kind.as_deref()?;
    let parent = item.parent.as_deref()?;
    let append = if kind == "slide" && parent == "/" {
        Append::Slides
    } else if !parent.starts_with("/slide[") {
        return None;
    } else if kind == "shape" || kind == "textbox" || is_connector(kind) {
        Append::Drawings
    } else {
        return None;
    };
    let size = item
        .props
        .iter()
        .flat_map(|p| p.iter())
        .try_fold(0, |size, (key, value)| {
            let key = key.as_str();
            let text = match append {
                Append::Slides
                    if !matches!(
                        key,
                        "name"
                            | "layout"
                            | "title"
                            | "text"
                            | "transition"
                            | "advanceClick"
                            | "advanceTime"
                            | "background"
                            | "hidden"
                    ) =>
                {
                    return None;
                },
                // An end named by a number can depend on the connectors
                // in front of it.
                Append::Drawings
                    if is_connector(kind)
                        && (key.eq_ignore_ascii_case("from") || key.eq_ignore_ascii_case("to")) =>
                {
                    value.as_text().filter(|path| path.starts_with('/'))?
                },
                _ => value.as_text().unwrap_or_default(),
            };
            Some(size + text.len())
        })?;
    Some((append, size))
}

/// Collects the items of the next group.
pub(super) struct Group<'a> {
    items: Vec<BatchItem<'a>>,
    append: Append,
    text: usize,
}

impl<'a> Group<'a> {
    /// An empty group if `item` can start one. The caller then pushes it.
    pub(super) fn start(item: &BatchItem<'_>) -> Option<Self> {
        joins(item).map(|(append, text)| Self {
            items: Vec::new(),
            append,
            text,
        })
    }

    /// Whether the item joins. The caller then pushes it.
    pub(super) fn admits(&mut self, item: &BatchItem<'_>) -> bool {
        match joins(item) {
            Some((append, text))
                if append == self.append
                    && self.items.len()
                        < match append {
                            Append::Slides => GROUP,
                            Append::Drawings => DRAWINGS,
                        }
                    && self.text + text <= GROUP_TEXT =>
            {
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
        history: &mut crate::transaction::ReadHistory,
    ) -> Result<()> {
        edit.flush_pending()?;
        let format = Some(FileFormat::Ppt);
        let items = self.items.as_slice();
        let mut at = 0;
        let mut end = items.len();
        // A file that refuses every item is not asked again for groups.
        let mut grouped = edit.groups_ppt();
        let mut refused = false;
        while at < items.len() {
            let run = &items[at..end];
            if grouped && run.len() > 1 {
                let bad = run
                    .iter()
                    .position(|item| admit(Verb::Add, item, format).is_err());
                let added = match bad {
                    Some(bad) => Err(Refused::Item(bad)),
                    None => edit.append_ppt(self.append, run)?,
                };
                match added {
                    Ok(paths) => {
                        edit.batch_revision(history)?;
                        results.extend(paths.into_iter().map(|path| {
                            ItemResult::Applied(Applied {
                                path: Some(Box::new(path)),
                                changed: true,
                                warnings: Box::default(),
                                found: 0,
                            })
                        }));
                        at = end;
                        end = items.len();
                    },
                    // First the items in front of it, then this one alone.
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
                Ok(applied) => {
                    // Custom limits and fallback runs publish each item.
                    // Release a discarded revision before the next append.
                    edit.batch_revision(history)?;
                    results.push(ItemResult::Applied(applied));
                },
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
