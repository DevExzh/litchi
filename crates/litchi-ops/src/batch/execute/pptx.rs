//! Keep structural commands in wire order until the native splice succeeds.
use super::buffer::fits;
use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, Verb, apply_item, best_effort,
};
use litchi_core::FileFormat;

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = Indexed<'i>>>;
type Indexed<'i> = (usize, BatchItem<'i>);

/// Group run appends or a dump's alternating box and text commands.
/// A declined group goes back through the normal dispatcher exactly once,
/// including its warning policy and its original wire indices.
#[derive(Default)]
pub(super) struct Appends<'i> {
    first: usize,
    retry: std::vec::IntoIter<BatchItem<'i>>,
}

fn copy(item: &BatchItem<'_>) -> bool {
    item.from.is_some()
        && item.parent.as_deref() == Some("/")
        && Verb::of(item) == Verb::Add
        && item.validate().is_ok()
        && super::fields(item, &["parent", "from", "index", "props"]).is_ok()
        && item.props.as_ref().is_none_or(|props| {
            props.len() <= 1 && props.iter().all(|(k, _)| k.eq_ignore_ascii_case("name"))
        })
}

fn run(item: &BatchItem<'_>) -> bool {
    item.from.is_none()
        && Verb::of(item) == Verb::Add
        && item.parent.is_some()
        && item
            .kind
            .as_deref()
            .is_some_and(|kind| kind.eq_ignore_ascii_case("run"))
}

fn remove_slide(item: &BatchItem<'_>) -> Option<usize> {
    if Verb::of(item) != Verb::Remove {
        return None;
    }
    let super::BatchOp::Remove { target } =
        super::admit(Verb::Remove, item, Some(FileFormat::Pptx)).ok()?
    else {
        return None;
    };
    let path = target.path()?.path();
    let [slide] = path.steps() else {
        return None;
    };
    let [litchi_core::selector::Predicate::Index(n)] = slide.predicates() else {
        return None;
    };
    (path.is_absolute() && slide.name().eq_ignore_ascii_case("slide")).then_some(n.get())
}

fn shape(item: &BatchItem<'_>) -> bool {
    candidate(item, Verb::Add) == Some(Group::Shapes)
}

fn refusal(edit: &Edit, item: &BatchItem<'_>, options: &Options) -> Option<crate::Error> {
    let format = Some(FileFormat::Pptx);
    let error = match super::admit(Verb::of(item), item, format) {
        Ok(op) => edit
            .independent_shape_refusal(&op)?
            .with_format(FileFormat::Pptx),
        Err(error) => error,
    };
    if super::fatal(&error)
        || options.unsupported == super::Unsupported::Warn
            && (error.code() == crate::Code::UnsupportedProperty
                || super::style_warning(item, format, &error).is_some())
    {
        return None;
    }
    Some(super::warnings::wire_error(item, error))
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
        options: &Options,
        results: &mut Vec<ItemResult>,
    ) -> Result<Option<Indexed<'i>>> {
        let limits = options.edit.semantic_limits_value();
        let limit = limits.max_operations();
        loop {
            if let Some(item) = self.retry.next() {
                self.first += 1;
                return Ok(Some((self.first - 1, item)));
            }
            let Some((first, item)) = source.next() else {
                return Ok(None);
            };
            if first >= limit {
                return Ok(Some((first, item)));
            }
            let mut remaining = limits.max_staged_bytes();
            if let Some(slide) = remove_slide(&item)
                && source
                    .peek()
                    .is_some_and(|(n, next)| *n < limit && remove_slide(next).is_some())
                && fits(&item, &mut remaining)
            {
                let mut positions = vec![slide];
                let mut group = vec![item];
                while let Some((_, next)) = source.next_if(|(n, next)| {
                    if *n < limit
                        && let Some(slide) = remove_slide(next)
                        && fits(next, &mut remaining)
                    {
                        positions.push(slide);
                        return true;
                    }
                    false
                }) {
                    group.push(next);
                }
                if let Some(reports) = edit.pptx_remove_slides(&positions)? {
                    for (index, messages) in (first..).zip(reports) {
                        let warnings = messages
                            .into_iter()
                            .map(|message| {
                                crate::Error::new(crate::Code::UnsupportedElement, message)
                                    .with_format(FileFormat::Pptx)
                                    .with_item(index)
                            })
                            .collect();
                        results.push(ItemResult::Applied(Applied {
                            changed: true,
                            path: None,
                            warnings,
                            found: 0,
                        }));
                    }
                } else {
                    self.first = first;
                    self.retry = group.into_iter();
                }
                continue;
            }
            let joins = |next: &BatchItem<'_>| {
                shape(next) || text(next) && refusal(edit, next, options).is_some()
            };
            if options.mode == BatchMode::BestEffort
                && shape(&item)
                && source
                    .peek()
                    .is_some_and(|(n, next)| *n < limit && joins(next))
                && fits(&item, &mut remaining)
            {
                let mut group = Vec::new();
                let mut known = Vec::new();
                let mut current = (first, item);
                loop {
                    let (index, item) = current;
                    if let Some(error) = refusal(edit, &item, options) {
                        known.push((index, ItemResult::Failed(error.with_item(index))));
                    } else {
                        group.push(item);
                    }
                    let Some(next) = source.next_if(|(n, next)| {
                        *n < limit && joins(next) && fits(next, &mut remaining)
                    }) else {
                        break;
                    };
                    current = next;
                }
                best_effort::shapes(edit, &group, options, results, known)?;
                continue;
            }
            let copies = copy(&item);
            let append = if copies { copy } else { run };
            if append(&item)
                && source.peek().is_some_and(|(i, next)| {
                    *i < limit && append(next) && next.parent == item.parent
                })
                && fits(&item, &mut remaining)
            {
                let mut group = vec![item];
                while let Some((_, next)) = source.next_if(|(i, next)| {
                    *i < limit
                        && append(next)
                        && next.parent == group[0].parent
                        && fits(next, &mut remaining)
                }) {
                    group.push(next);
                }
                if options.mode == BatchMode::BestEffort && !copies {
                    best_effort::shapes(edit, &group, options, results, Vec::new())?;
                } else if group.len() == 1 || publish(edit, &group, results)? == 0 {
                    self.first = first;
                    self.retry = group.into_iter();
                }
                continue;
            }
            // The paired splice only fills empty shapes. A box that
            // already supplies its text cannot start or extend a pair.
            let pairable = |add: &BatchItem<'_>| {
                if copies {
                    return copy(add);
                }
                shape(add)
                    && (options.mode == BatchMode::Atomic
                        || !add.props.as_ref().is_some_and(|props| {
                            props
                                .iter()
                                .any(|(key, _)| key.eq_ignore_ascii_case("text"))
                        }))
            };
            if !pairable(&item)
                || !source
                    .peek()
                    .is_some_and(|(i, next)| *i < limit && text(next))
                || (!copies && !edit.starts_pptx_shapes(&item))
                || !fits(&item, &mut remaining)
            {
                return Ok(Some((first, item)));
            }
            let mut group = vec![item];
            while let Some((_, set)) =
                source.next_if(|(i, next)| *i < limit && text(next) && fits(next, &mut remaining))
            {
                group.push(set);
                let Some((_, add)) = source.next_if(|(i, next)| {
                    *i < limit && pairable(next) && fits(next, &mut remaining)
                }) else {
                    break;
                };
                group.push(add);
            }
            // An unpaired final add can still start an ordinary append group.
            let paired = group.len() / 2 * 2;
            let count = if paired > 0 && options.mode == BatchMode::BestEffort && !copies {
                // Consume the pair even if it cannot join, so the next set
                // cannot read past a buffered, unpaired add.
                best_effort::shapes(edit, &group[..paired], options, results, Vec::new())?;
                paired
            } else if paired >= 4 {
                publish(edit, &group[..paired], results)?
            } else {
                0
            };
            if count < group.len() {
                self.first = first + count;
                group.drain(..count);
                self.retry = group.into_iter();
            }
        }
    }
}

/// Only commands handled by the same native writer can share a splice.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Group {
    Shapes,
    Animations,
    Zooms,
}

pub(super) fn candidate(item: &BatchItem<'_>, verb: Verb) -> Option<Group> {
    if Verb::of(item) != verb || item.from.is_some() {
        return None;
    }
    if verb == Verb::Add {
        let kind = item.kind.as_deref()?;
        if item.props.as_ref().is_some_and(|props| {
            props.iter().any(|(k, v)| {
                crate::format::pptx::stacking::key(k.as_str())
                    || (k.eq_ignore_ascii_case("link")
                        && v.as_text().is_some_and(|s| {
                            !s.trim().is_empty() && !s.trim().eq_ignore_ascii_case("none")
                        }))
            })
        }) {
            return None;
        }
        if kind.eq_ignore_ascii_case("shape") || kind.eq_ignore_ascii_case("textbox") {
            // A positioned add depends on the drawings left by earlier items.
            // The append splice cannot decide its placement or its refusal.
            (item.index.is_none() && item.before.is_none() && item.after.is_none())
                .then_some(Group::Shapes)
        } else if crate::format::pptx::animation::kind(kind) {
            Some(Group::Animations)
        } else if crate::format::pptx::zoom::kind(kind) {
            Some(Group::Zooms)
        } else {
            None
        }
    } else {
        let path = item.path.as_deref()?;
        match verb {
            Verb::Set | Verb::Remove if path.contains("/animation[") => Some(Group::Animations),
            Verb::Remove if path.rsplit('/').next()?.starts_with("shape[") => Some(Group::Shapes),
            _ => None,
        }
    }
}

pub(super) fn publish(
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
    options: &Options,
    first: usize,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    if options.mode == BatchMode::BestEffort {
        return best_effort::shapes(edit, group, options, results, Vec::new());
    }
    let unsupported = options.unsupported;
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
            apply(edit, verb, left, options, index, results)?;
            return apply(edit, verb, right, options, index + left.len(), results);
        }
    }
    Ok(())
}
