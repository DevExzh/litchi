//! Keep structural commands in wire order until the native splice succeeds.
use super::{Applied, BatchItem, Edit, ItemResult, Result, Unsupported, Verb, apply_item};
use litchi_core::FileFormat;

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = Indexed<'i>>>;
type Indexed<'i> = (usize, BatchItem<'i>);

/// A dump alternates an empty box and the assignment of its paragraphs.
/// A declined group goes back through the normal dispatcher exactly once,
/// including its warning policy and its original wire indices.
#[derive(Default)]
pub(super) struct Appends<'i> {
    first: usize,
    retry: std::vec::IntoIter<BatchItem<'i>>,
}

fn append(item: &BatchItem<'_>) -> bool {
    Verb::of(item) == Verb::Add
        && item.parent.is_some()
        && item.kind.as_deref().is_some_and(|kind| {
            kind.eq_ignore_ascii_case("run") || kind.eq_ignore_ascii_case("table")
        })
}

fn shape(item: &BatchItem<'_>) -> bool {
    candidate(item, Verb::Add)
        && item.kind.as_deref().is_some_and(|kind| {
            kind.eq_ignore_ascii_case("shape") || kind.eq_ignore_ascii_case("textbox")
        })
}

fn text(item: &BatchItem<'_>) -> bool {
    Verb::of(item) == Verb::Set
        && item.props.as_ref().is_some_and(|props| {
            props.len() == 1
                && props.iter().any(|(key, value)| {
                    key.eq_ignore_ascii_case("text")
                        && value.as_text().is_some_and(|s| !s.is_empty())
                })
        })
}

impl<'i> Appends<'i> {
    pub(super) fn buffered(&self) -> bool {
        self.retry.len() != 0
    }

    pub(super) fn next(
        &mut self,
        source: &mut Input<'_, 'i>,
        edit: &mut Edit,
        limit: usize,
        results: &mut Vec<ItemResult>,
    ) -> Result<Option<Indexed<'i>>> {
        loop {
            if let Some(item) = self.retry.next() {
                self.first += 1;
                return Ok(Some((self.first - 1, item)));
            }
            let Some((first, item)) = source.next() else {
                return Ok(None);
            };
            if append(&item)
                && source.peek().is_some_and(|(i, next)| {
                    *i < limit
                        && append(next)
                        && next.kind == item.kind
                        && next.parent == item.parent
                })
            {
                let mut group = vec![item];
                while let Some((_, next)) = source.next_if(|(i, next)| {
                    *i < limit
                        && append(next)
                        && next.kind == group[0].kind
                        && next.parent == group[0].parent
                }) {
                    group.push(next);
                }
                if publish(edit, &group, results)? == 0 {
                    self.first = first;
                    self.retry = group.into_iter();
                }
                continue;
            }
            if !shape(&item)
                || !source
                    .peek()
                    .is_some_and(|(i, next)| *i < limit && text(next))
                || !edit.starts_pptx_shapes(&item)
            {
                return Ok(Some((first, item)));
            }
            let mut group = vec![item];
            while let Some((_, set)) = source.next_if(|(i, next)| *i < limit && text(next)) {
                group.push(set);
                let Some((_, add)) = source.next_if(|(i, next)| *i < limit && shape(next)) else {
                    break;
                };
                group.push(add);
            }
            // An unpaired final add can still start an ordinary append group.
            let paired = group.len() / 2 * 2;
            let count = if paired >= 4 {
                publish(edit, &group[..paired], results)?
            } else {
                0
            };
            self.first = first + count;
            group.drain(..count);
            self.retry = group.into_iter();
        }
    }
}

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

fn publish(
    edit: &mut Edit,
    group: &[BatchItem<'_>],
    results: &mut Vec<ItemResult>,
) -> Result<usize> {
    let Some(paths) = edit.pptx_shapes(group)? else {
        return Ok(0);
    };
    let count = paths.len();
    results.extend(paths.into_iter().map(|path| {
        ItemResult::Applied(Applied {
            path,
            changed: true,
            warnings: Box::default(),
            found: 0,
        })
    }));
    Ok(count)
}

pub(super) fn apply(
    edit: &mut Edit,
    verb: Verb,
    group: &[BatchItem<'_>],
    unsupported: Unsupported,
    first: usize,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let mut rest = &group[publish(edit, group, results)?..];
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
