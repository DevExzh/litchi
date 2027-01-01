//! Apply ODP additions and consecutive slide settings in runs.
use super::{
    Applied, BatchItem, BatchOp, Edit, FileFormat, ItemResult, Options, Result, TransactionError,
    Verb, admit, apply_item, fatal,
};

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Group {
    Slides,
    Drawings,
    Groups,
    Settings,
    Notes,
    Paragraphs,
    Runs,
}

fn paragraph(path: &str) -> Option<(usize, usize)> {
    let (page, paragraph) = path
        .strip_prefix("/slide[")?
        .split_once("]/notes/paragraph[")?;
    Some((
        page.parse().ok()?,
        paragraph.strip_suffix(']')?.parse().ok()?,
    ))
}

fn candidate(item: &BatchItem<'_>) -> Option<Group> {
    if Verb::of(item) == Verb::Set {
        if paragraph(item.path.as_deref()?).is_some() {
            return Some(Group::Paragraphs);
        }
        let props = item.props.as_ref()?;
        if (1..=2).contains(&props.len())
            && props
                .iter()
                .all(|(k, _)| matches!(k.as_str(), "title" | "description"))
            && ["/shape[", "/group[", "/connector["]
                .iter()
                .any(|kind| item.path.as_deref().is_some_and(|p| p.contains(kind)))
        {
            return Some(Group::Settings);
        }
        return (props.len() == 1 && props.as_slice()[0].0.as_str() == "placeholderType"
            || (1..=2).contains(&props.len())
                && props
                    .iter()
                    .all(|(k, _)| matches!(k.as_str(), "layout" | "transition")))
        .then_some(Group::Settings);
    }
    if Verb::of(item) != Verb::Add {
        return None;
    }
    Some(match item.kind.as_deref()? {
        "slide"
            if item.parent.as_deref() == Some("/")
                && item
                    .props
                    .as_ref()
                    .is_some_and(|p| p.len() == 1 && p.get(crate::Key::wire("name")).is_some()) =>
        {
            Group::Slides
        },
        "shape" | "connector" => Group::Drawings,
        "group" => Group::Groups,
        "comment" => Group::Settings,
        "notes" => Group::Notes,
        "run" if paragraph(item.parent.as_deref()?).is_some() => Group::Runs,
        "hyperlink" if linked_paragraph(item).is_some() => Group::Runs,
        _ => return None,
    })
}

fn linked_paragraph(item: &BatchItem<'_>) -> Option<(usize, usize)> {
    let (parent, run) = item.parent.as_deref()?.rsplit_once("/run[")?;
    run.strip_suffix(']')?.parse::<usize>().ok()?;
    paragraph(parent)
}

pub(super) fn starts(item: &BatchItem<'_>, atomic: bool, replay: bool) -> Option<Group> {
    let group = candidate(item)?;
    if group == Group::Slides {
        return replay.then_some(group);
    }
    // Atomic batches already stage ordinary sets and appends. Buffer the
    // interleaved passes of a dump and the additions that need a retry.
    (!atomic
        || replay && !matches!(group, Group::Drawings | Group::Groups)
        || matches!(item.kind.as_deref(), Some("comment" | "hyperlink")))
    .then_some(group)
}

pub(super) fn apply_group<'i>(
    group: Group,
    source: &mut Input<'_, 'i>,
    first: BatchItem<'i>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let limits = options.edit.semantic_limits_value();
    let mut items = vec![first];
    let mut left = limits.max_staged_bytes();
    let mut linked = if group == Group::Runs {
        linked_paragraph(&items[0])
    } else {
        None
    };
    while let Some((index, next)) = source.peek() {
        if *index >= limits.max_operations()
            || candidate(next) != Some(group)
                && !(group == Group::Slides
                    && candidate(next) == Some(Group::Drawings)
                    && next.kind.as_deref() == Some("shape")
                    && next
                        .props
                        .as_ref()
                        .is_some_and(crate::format::odp::write::coalesce::slide_box)
                    && items.last().is_some_and(|last| {
                        last.kind.as_deref() == Some("slide") || next.parent == last.parent
                    }))
            || matches!(group, Group::Drawings | Group::Groups) && next.parent != items[0].parent
        {
            break;
        }
        // A link can split its span. Never move a later append ahead of a
        // link on the same paragraph (or let it supply a missing target).
        if group == Group::Runs {
            if let Some(pos) = linked_paragraph(next) {
                linked = linked.max(Some(pos));
            } else if paragraph(next.parent.as_deref().unwrap_or_default()) <= linked {
                break;
            }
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
    edit.flush_pending()?;
    super::report_changes(edit, results);
    apply(edit, &items, options, results)
}

fn apply(
    edit: &mut Edit,
    mut items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let mut interleave = true;
    while !items.is_empty() {
        let start = results.len();
        if items.len() > 1 {
            // Empty slides and unsupported properties use ordinary dispatch.
            // A publication failure rolls back this attempt before splitting.
            let deferred = |item: &BatchItem<'_>| {
                interleave && matches!(item.kind.as_deref(), Some("comment" | "hyperlink"))
            };
            let mut delayed = false;
            let grouped = edit.isolated(|tx| {
                for item in items {
                    let at = results.len();
                    let mut path = None;
                    let mut changed = true;
                    if Verb::of(item) == Verb::Set {
                        let Ok((target, props)) = super::set_fields(item) else {
                            break;
                        };
                        let Ok(Some(value)) = tx.coalesce_set(target, props, at) else {
                            break;
                        };
                        changed = value;
                    } else if deferred(item) {
                        // Comments do not change slide settings. Resolve links
                        // only once the preceding runs have been published.
                        delayed = true;
                    } else {
                        let Ok(BatchOp::Add { parent, node }) =
                            admit(Verb::Add, item, Some(FileFormat::Odp))
                        else {
                            break;
                        };
                        let Some(added) = tx.coalesce_add(parent, node, at)? else {
                            break;
                        };
                        path = Some(Box::new(added));
                    }
                    results.push(ItemResult::Applied(Applied {
                        changed,
                        path,
                        found: 0,
                        warnings: super::warnings::odp_notices(tx.odp_removals(at), at).collect(),
                    }));
                }
                // Only the page style planner knows which transitions were
                // unchanged. Collect its answers before isolation ends.
                tx.flush_pending()?;
                super::report_changes(tx, results);
                if !delayed {
                    return Ok(());
                }
                for (offset, item) in items[..results.len() - start].iter().enumerate() {
                    if !deferred(item) {
                        continue;
                    }
                    let at = start + offset;
                    let BatchOp::Add { parent, node } =
                        admit(Verb::Add, item, Some(FileFormat::Odp))?
                    else {
                        unreachable!("admitted add")
                    };
                    let Some(path) = tx.coalesce_add(parent, node, at)? else {
                        return Err(super::invalid("ODP addition needs individual dispatch"));
                    };
                    if let ItemResult::Applied(applied) = &mut results[at] {
                        applied.path = Some(Box::new(path));
                    }
                }
                Ok(())
            });
            if let Err(error) = grouped {
                results.truncate(start);
                // Repeating settings can already have published many steps.
                // Retry a refused addition in wire order just once, without
                // replaying those settings at every level of a split.
                if delayed && error.code() != crate::Code::LimitExceeded {
                    interleave = false;
                    continue;
                }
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
            Err(e) if options.mode == super::BatchMode::BestEffort && !fatal(&e) => {
                ItemResult::Failed(e.with_item(at))
            },
            Err(e) => return Err(e.with_item(at)),
        });
        items = rest;
    }
    Ok(())
}
