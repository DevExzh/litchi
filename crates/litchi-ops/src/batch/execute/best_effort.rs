//! Publish compatible commands together. A retry always starts at the
//! preceding successful revision and re-resolves paths in wire order.

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
use super::{Applied, BatchOp, File, admit, report_changes};
use super::{
    BatchItem, BatchMode, Code, Edit, FileFormat, ItemResult, Options, Result, TransactionError,
    Unsupported, Verb, apply_item, fatal,
};

/// Run and picture additions emitted together by a DOC body dump. Each
/// keeps its own rollback point, just like the replay's direct settings.
#[cfg(feature = "doc")]
fn inline(edit: &Edit, item: &BatchItem<'_>) -> bool {
    edit.doc_replay
        && Verb::of(item) == Verb::Add
        && matches!(item.kind.as_deref(), Some("run" | "picture"))
        && item
            .parent
            .as_deref()
            .is_some_and(|p| p.starts_with("/body/p["))
}

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
pub(super) fn starts(
    file: &File,
    _edit: &Edit,
    item: &BatchItem<'_>,
    replay: bool,
    #[cfg(feature = "odt")] outline: &mut bool,
) -> bool {
    if !replay && matches!(file.format(), Some(FileFormat::Docx | FileFormat::Xls)) {
        return false;
    }
    // Standalone paragraph formatting gains nothing from a second savepoint.
    // Only a dump on the blank template needs to fold its trailing settings.
    #[cfg(feature = "doc")]
    if matches!(file, File::Doc(_)) && !_edit.doc_replay && Verb::of(item) != Verb::Add {
        return false;
    }
    #[cfg(feature = "odt")]
    if matches!(file, File::Odt(_)) {
        if !_edit.odt_replay || !_edit.supports_coalesced_add() {
            return false;
        }
        *outline = *outline || crate::format::odt::write::coalesce::starts_outline(item);
        if !*outline && !crate::format::odt::write::coalesce::cell_command(item) {
            return false;
        }
    }
    #[cfg(feature = "doc")]
    if inline(_edit, item) {
        return true;
    }
    candidate(file, item)
}

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
pub(super) fn continues(
    file: &File,
    _edit: &Edit,
    _first: &BatchItem<'_>,
    next: &BatchItem<'_>,
) -> bool {
    #[cfg(feature = "doc")]
    if inline(_edit, _first) {
        return inline(_edit, next);
    }
    candidate(file, next)
}

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
fn candidate(file: &File, item: &BatchItem<'_>) -> bool {
    match file {
        #[cfg(feature = "docx")]
        File::Docx(_) => super::docx::replay_append(item),
        #[cfg(feature = "xls")]
        File::Xls(_) => Verb::of(item) == Verb::Set
            && item.props.as_ref().is_some_and(
                |p| matches!(p.as_slice(), [(k, _)] if matches!(k.as_str(), "value" | "height")),
            ),
        #[cfg(feature = "odt")]
        File::Odt(_) => {
            crate::format::odt::write::coalesce::cell_command(item)
                || crate::format::odt::write::coalesce::replay_group(item).is_some()
        },
        #[cfg(feature = "pptx")]
        File::Pptx(_) => {
            Verb::of(item) == Verb::Set
                && item.path.as_deref().is_none_or(|path| {
                    path.trim().is_empty()
                        || path.starts_with("/slide[") && !path.contains("/animation[")
                })
        },
        #[cfg(feature = "doc")]
        File::Doc(_) => {
            // Formatting between appends shares their history budget during
            // replay. Text replacements need the ordinary per-command saves.
            if Verb::of(item) == Verb::Set {
                return item
                    .path
                    .as_deref()
                    .is_some_and(|p| p.starts_with("/body/p["))
                    && item.props.as_ref().is_some_and(|props| {
                        !crate::find::requested(props)
                            && !props.iter().any(|(k, _)| k.eq_ignore_ascii_case("text"))
                    });
            }
            Verb::of(item) == Verb::Add
                && item.kind.as_deref().is_none_or(|k| {
                    k.eq_ignore_ascii_case("paragraph") || k.eq_ignore_ascii_case("p")
                })
                && item
                    .parent
                    .as_deref()
                    .or(item.path.as_deref())
                    .is_none_or(|p| p.trim().is_empty() || p == "/body")
        },
        _ => false,
    }
}

pub(super) fn single(
    format: FileFormat,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    mode: BatchMode,
    unsupported: Unsupported,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    let result = apply_item(Some(format), edit, Verb::of(item), item, unsupported, index);
    results.push(match result {
        Ok(done) => ItemResult::Applied(done),
        Err(e) if mode == BatchMode::Atomic || fatal(&e) => return Err(e.with_item(index)),
        Err(e) => ItemResult::Failed(e.with_item(index)),
    });
    Ok(())
}

#[cfg(all(
    feature = "xlsx",
    any(
        feature = "odt",
        feature = "doc",
        feature = "docx",
        feature = "xls",
        feature = "pptx"
    )
))]
use super::xlsx::Input;
#[cfg(all(
    not(feature = "xlsx"),
    any(
        feature = "odt",
        feature = "doc",
        feature = "docx",
        feature = "xls",
        feature = "pptx"
    )
))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = (usize, BatchItem<'i>)>>;

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
pub(super) fn direct<'i>(
    file: &File,
    edit: &mut Edit,
    first: BatchItem<'i>,
    input: &mut Input<'_, 'i>,
    options: &Options,
    results: &mut Vec<ItemResult>,
    #[cfg(feature = "doc")] compact_doc: &mut bool,
) -> Result<()> {
    let limits = options.edit.semantic_limits_value();
    // DOC keeps commands for a second, compact attempt only when the
    // ordinary saves run out of history. Bound the live retry buffer
    // independently of both the caller's limits and the document size.
    let (count, mut budget) = if file.format() == Some(FileFormat::Doc) {
        (256, limits.max_staged_bytes().min(1 << 20))
    } else {
        (usize::MAX, limits.max_staged_bytes())
    };
    #[cfg(feature = "odt")]
    let count = if matches!(file, File::Odt(_)) {
        use crate::format::odt::write::coalesce;
        if coalesce::cell_command(&first)
            && first.command == "set"
            && first
                .props
                .as_ref()
                .is_some_and(|props| props.get(crate::Key::wire("value")).is_some())
        {
            coalesce::VALUE_GROUP
        } else {
            coalesce::REPLAY_WINDOW
        }
    } else {
        count
    };
    let formatting = file.format() == Some(FileFormat::Doc) && Verb::of(&first) == Verb::Set;
    let mut items = vec![first];
    if super::buffer::fits(&items[0], &mut budget) {
        while let Some((_, item)) = input.next_if(|(n, next)| {
            items.len() < count
                && *n < limits.max_operations()
                && (!formatting || Verb::of(next) == Verb::Set)
                && continues(file, edit, &items[0], next)
                && super::buffer::fits(next, &mut budget)
        }) {
            items.push(item);
        }
    }
    let format = file.format().expect("a batch candidate has a format");
    #[cfg(feature = "doc")]
    if format == FileFormat::Doc {
        results
            .try_reserve(items.len())
            .map_err(|source| TransactionError::Allocation { source })?;
        let Options {
            mode, unsupported, ..
        } = *options;
        let first_result = results.len();
        let mut apply = |edit: &mut Edit, item: &BatchItem<'_>| {
            single(format, edit, item, mode, unsupported, results)
        };
        if formatting || inline(edit, &items[0]) {
            return edit.doc_replay_formatting(&items, apply);
        }
        if !*compact_doc {
            // Preserve the physical layout of individual compound-file saves
            // wherever their history fits. After overflow later blocks can
            // go straight to the compact native edit.
            let attempt = edit.doc_history(|edit| {
                for item in &items {
                    apply(edit, item)?;
                }
                Ok(())
            });
            match attempt {
                Err(e) if !fatal(&e) || e.code() == Code::LimitExceeded => {
                    *compact_doc = e.code() == Code::LimitExceeded;
                    results.truncate(first_result)
                },
                other => return other,
            }
        }
    }
    publish(
        format,
        edit,
        &items,
        options,
        results,
        Vec::new(),
        &mut |edit, items, options, results, _| {
            edit.isolated(|edit| {
                for item in items {
                    stage(format, edit, item, options, results)?;
                }
                edit.flush_pending()?;
                report_changes(edit, results);
                Ok(())
            })?;
            Ok(items.len())
        },
    )
}

#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx"
))]
fn stage(
    format: FileFormat,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let Options {
        mode, unsupported, ..
    } = *options;
    let index = results.len();
    let joined = match admit(Verb::of(item), item, Some(format)) {
        Err(error) if !fatal(&error) => {
            results.push(ItemResult::Failed(
                super::warnings::wire_error(item, error).with_item(index),
            ));
            return Ok(());
        },
        #[cfg(feature = "pptx")]
        Ok(BatchOp::Set { target, props })
            if format == FileFormat::Pptx && !crate::find::requested(&props) =>
        {
            match edit.plan_pptx(&target, &props) {
                Ok(Some(plan)) if unsupported == Unsupported::Warn && plan.mixed_key.is_some() => {
                    None
                },
                Ok(Some(plan)) => edit
                    .stage_pptx(plan, &target, &props, index)?
                    .map(|changed| (changed, None)),
                // Planning reads the target without staging a mutation.
                Err(error)
                    if !fatal(&error)
                        && (unsupported == Unsupported::Refuse
                            || error.code() != Code::UnsupportedProperty
                                && super::style_warning(item, Some(format), &error).is_none()) =>
                {
                    results.push(ItemResult::Failed(
                        super::warnings::wire_error(item, error).with_item(index),
                    ));
                    return Ok(());
                },
                _ => None,
            }
        },
        #[cfg(any(feature = "doc", feature = "odt", feature = "xls"))]
        Ok(BatchOp::Set { props, .. })
            if matches!(format, FileFormat::Doc | FileFormat::Odt | FileFormat::Xls) =>
        {
            edit.coalesce_set(item.path.as_deref().expect("admitted set"), &props, index)?
                .map(|changed| (changed, None))
        },
        #[cfg(any(feature = "doc", feature = "docx", feature = "odt"))]
        Ok(BatchOp::Add { parent, node }) => {
            #[cfg(feature = "doc")]
            if format == FileFormat::Doc
                && let Err(error) = node.check_doc_append()
                && !fatal(&error)
                && (unsupported == Unsupported::Refuse || error.code() != Code::UnsupportedProperty)
            {
                results.push(ItemResult::Failed(
                    super::warnings::wire_error(item, error).with_item(index),
                ));
                return Ok(());
            }
            edit.coalesce_add(parent, node, index)?
                .map(|path| (true, Some(Box::new(path))))
        },
        _ => None,
    };
    if let Some((changed, path)) = joined {
        results.push(ItemResult::Applied(Applied {
            path,
            changed,
            warnings: Box::default(),
            found: 0,
        }));
        return Ok(());
    }
    edit.flush_pending()?;
    single(format, edit, item, mode, unsupported, results)
}

#[cfg(feature = "pptx")]
pub(super) fn shapes(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
    known: Vec<Known>,
) -> Result<()> {
    publish(
        FileFormat::Pptx,
        edit,
        items,
        options,
        results,
        known,
        &mut |edit, items, _, results, _| {
            let first = results.len();
            if super::pptx::publish(edit, items, results)? == 0
                && Verb::of(&items[0]) == Verb::Remove
            {
                edit.missing_pptx_removals(items, &mut |error| {
                    results.push(ItemResult::Failed(error.with_item(results.len())));
                });
            }
            Ok(results.len() - first)
        },
    )
}

/// A wire index and a result established before attempting publication.
pub(super) type Known = (usize, ItemResult);
type Attempt<'a> = dyn FnMut(&mut Edit, &[BatchItem<'_>], &Options, &mut Vec<ItemResult>, &[Known]) -> Result<usize>
    + 'a;

/// The splice omitted these commands. Restore their results at their wire
/// indices before issuing a singleton or starting another window.
fn fill(gaps: &mut std::vec::IntoIter<Known>, results: &mut Vec<ItemResult>) {
    while gaps
        .as_slice()
        .first()
        .is_some_and(|(at, _)| *at == results.len())
    {
        results.push(gaps.next().expect("checked gap").1);
    }
}

/// The native attempt publishes a prefix or leaves the document unchanged.
/// Only RTF can confirm a refusal cheaply enough to retry the same window.
pub(super) fn publish(
    format: FileFormat,
    edit: &mut Edit,
    mut items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
    omitted: Vec<Known>,
    attempt: &mut Attempt<'_>,
) -> Result<()> {
    results
        .try_reserve(items.len() + omitted.len())
        .map_err(|source| TransactionError::Allocation { source })?;
    let Options {
        mode, unsupported, ..
    } = *options;
    let mut gaps = omitted.into_iter();
    fill(&mut gaps, results);
    // RTF keeps confirmed items in the input to apply supported properties
    // alongside the warnings from each standalone check.
    let mut known: Vec<Known> = Vec::new();
    let mut width = items.len();
    let mut good = 0;
    while let Some((item, tail)) = items.split_first() {
        let count = width.min(items.len());
        if count >= 2 {
            let first = results.len();
            let group = &items[..count];
            match attempt(edit, group, options, results, &known) {
                Ok(n) if n > 0 => {
                    if !gaps.as_slice().is_empty() {
                        for result in results.split_off(first) {
                            results.push(result);
                            fill(&mut gaps, results);
                        }
                    }
                    items = &items[n..];
                    if n == count {
                        width = count.saturating_mul(2);
                    } else {
                        // A structural edit may fill the source slide cache.
                        // Once the boundary item has run, the entire suffix
                        // is eligible on the new revision.
                        single(format, edit, &items[0], mode, unsupported, results)?;
                        items = &items[1..];
                        fill(&mut gaps, results);
                        width = items.len();
                    }
                    good = 0;
                },
                Err(e) if fatal(&e) && e.code() != Code::LimitExceeded => return Err(e),
                declined => {
                    let staged = results.len();
                    results.truncate(first);
                    let width_hint = if let Err(error) = declined {
                        // A publication error can identify an earlier item
                        // than the number of commands already staged.
                        let at = error.item().unwrap_or(staged);
                        // Only a refusal located at the command being admitted
                        // can abort an atomic group before confirming the prefix.
                        if mode == BatchMode::Atomic
                            && at == staged
                            && at < first + count
                            && error.code() != Code::LimitExceeded
                            && (error.code() != Code::UnsupportedProperty
                                || unsupported == Unsupported::Refuse)
                            && (error.item().is_some() || error.code() == Code::InvalidValue)
                        {
                            return Err(error.with_item(at));
                        }
                        #[cfg(feature = "rtf")]
                        if format == FileFormat::Rtf
                            && !fatal(&error)
                            && known.last().is_none_or(|(i, _)| *i < at)
                            && let Some(outcome) = super::rtf::confirm(
                                edit, group, options, results, &known, at, &error,
                            )
                        {
                            known.push((at, outcome?));
                            continue;
                        }
                        // Only a wire index counts skipped commands. A staging
                        // count already measures the compact input.
                        let skipped = if error.item().is_some() {
                            gaps.as_slice().partition_point(|(i, _)| *i < at)
                        } else {
                            0
                        };
                        at.saturating_sub(first).saturating_sub(skipped)
                    } else {
                        count / 2
                    };
                    width = width_hint.clamp(1, count / 2);
                    good = 0;
                    continue;
                },
            }
        } else {
            single(format, edit, item, mode, unsupported, results)?;
            items = tail;
            let applied = matches!(results.last(), Some(ItemResult::Applied(_)));
            fill(&mut gaps, results);
            // Two successes before growing avoid a repeated failed attempt
            // when every second command is refused.
            if applied {
                good += 1;
                if good >= 2 {
                    width = 2;
                }
            } else {
                good = 0;
            }
        }
        known.retain(|(i, _)| *i >= results.len());
    }
    Ok(())
}

#[cfg(all(test, feature = "pptx"))]
#[test]
fn a_publication_index_counts_preflight_misses_but_the_window_does_not() {
    let file = crate::create(FileFormat::Pptx).unwrap();
    let refusal = |at| crate::Error::new(Code::InvalidValue, "invalid width").with_item(at);
    let omitted = [0, 2, 3, 10]
        .map(|i| (i, ItemResult::Failed(refusal(i))))
        .into();
    let options = Options::new().mode(BatchMode::BestEffort);
    let mut results = Vec::new();
    let mut windows = Vec::new();
    file.edit(|edit| {
        publish(
            FileFormat::Pptx,
            edit,
            &vec![BatchItem::new("add"); 8],
            &options,
            &mut results,
            omitted,
            &mut |_, group, _, results, _| {
                windows.push(group.len());
                results.extend(group.iter().map(|_| {
                    ItemResult::Applied(Applied {
                        path: None,
                        changed: true,
                        warnings: Box::default(),
                        found: 0,
                    })
                }));
                if windows.len() == 1 {
                    // The first two candidates have wire indices 1 and 4.
                    return Err(refusal(5));
                }
                Ok(group.len())
            },
        )
    })
    .unwrap();
    assert_eq!(windows, [8, 2, 4, 2]);
    assert_eq!(results.len(), 12);
    for (i, result) in results.iter().enumerate() {
        match result {
            ItemResult::Failed(e) => assert_eq!(e.item(), Some(i)),
            ItemResult::Applied(_) => assert!(![0, 2, 3, 10].contains(&i)),
            ItemResult::Read(_) => panic!("unexpected read in an add-only batch"),
        }
    }
}
