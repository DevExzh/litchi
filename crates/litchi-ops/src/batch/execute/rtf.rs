//! RTF style, fill and script refusals can surface only when a joined
//! native edit is published. Keep that publication inside a savepoint so
//! warning mode can retry the refused assignment on its own.

use super::{
    Applied, BatchItem, BatchMode, Code, Edit, ItemResult, Result, Unsupported, Verb, apply_item,
    best_effort, set_fields,
};
use litchi_core::FileFormat;

// Cell paragraphs and runs publish independently, even when the same
// property on a body paragraph would join a deferred edit.
pub(super) fn cell_text(item: &BatchItem<'_>) -> bool {
    item.path.as_deref().is_some_and(|path| {
        let mut parts = path.split('/');
        parts.nth(4).is_some_and(|step| {
            let name = step.split('[').next().unwrap_or_default();
            name.eq_ignore_ascii_case("tc") || name.eq_ignore_ascii_case("cell")
        }) && parts.next().is_some()
    })
}

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    Verb::of(item) == Verb::Set
        && !cell_text(item)
        && item
            .props
            .as_ref()
            .is_some_and(crate::format::rtf::write::coalesce::deferred_set)
}

pub(super) fn apply(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let first = results.len();
    if let [item] = items {
        return best_effort::single(
            FileFormat::Rtf,
            edit,
            item,
            BatchMode::Atomic,
            Unsupported::Warn,
            results,
        );
    }
    let attempt = edit.isolated(|edit| {
        for item in items {
            let index = results.len();
            let (path, props) = set_fields(item).map_err(|e| e.with_item(index))?;
            let joined = match edit.coalesce_set(path, props, index) {
                Ok(joined) => joined,
                Err(e) if e.item().is_some() => return Err(e),
                Err(e) if e.code() == Code::UnsupportedProperty => {
                    if let Some(applied) = super::warnings::retry_join(
                        Some(FileFormat::Rtf),
                        edit,
                        path,
                        props,
                        index,
                        e,
                    )? {
                        results.push(ItemResult::Applied(applied));
                        continue;
                    }
                    None
                },
                Err(e) => return Err(e.with_item(index)),
            };
            if let Some(changed) = joined {
                results.push(ItemResult::Applied(Applied {
                    changed,
                    path: None,
                    warnings: Box::default(),
                    found: 0,
                }));
            } else {
                best_effort::single(
                    FileFormat::Rtf,
                    edit,
                    item,
                    BatchMode::Atomic,
                    Unsupported::Warn,
                    results,
                )?;
            }
        }
        Ok(())
    });
    match attempt {
        Ok(_) => Ok(()),
        Err(e) if e.code() == Code::UnsupportedProperty => {
            results.truncate(first);
            let (left, right) = items.split_at(items.len() / 2);
            apply(edit, left, results)?;
            apply(edit, right, results)
        },
        Err(e) => Err(e),
    }
}

pub(super) fn bookmark_add(item: &BatchItem<'_>) -> bool {
    item.kind
        .as_deref()
        .is_some_and(|kind| kind.eq_ignore_ascii_case("bookmark"))
}

pub(super) fn paragraph_add(item: &BatchItem<'_>) -> bool {
    item.parent.as_deref().or(item.path.as_deref()) == Some("/body")
        && item.kind.as_deref().is_some_and(|kind| {
            kind.eq_ignore_ascii_case("paragraph") || kind.eq_ignore_ascii_case("p")
        })
}

/// Check a suspected refusal against the accepted prefix. Roll back the
/// prefix too, so one discarded command does not split the body history.
pub(super) fn confirm(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
    known: &[best_effort::Known],
    at: usize,
    refusal: &super::Error,
) -> Option<Result<ItemResult>> {
    let first = results.len();
    let item = items.get(at.checked_sub(first)?)?;
    let mut outcome = None;
    let _ = edit.isolated(|edit| {
        attempt(edit, &items[..at - first], options, results, known)?;
        outcome = Some(
            best_effort::single(
                FileFormat::Rtf,
                edit,
                item,
                options.mode,
                options.unsupported,
                results,
            )
            .map(|()| results.pop().expect("single command recorded its result")),
        );
        Err::<(), _>(refusal.clone())
    });
    results.truncate(first);
    outcome
}

/// Use standalone argument validation before an invalid object can flush
/// the body. The draft is untouched, so the next item still sees its paths.
fn stage(
    edit: &mut Edit,
    item: &BatchItem<'_>,
    options: &super::Options,
    index: usize,
    known: Option<&ItemResult>,
) -> Result<ItemResult> {
    let format = Some(FileFormat::Rtf);
    let mut reduced = None;
    let mut warnings = Vec::new();
    if let Some(confirmed) = known {
        let ItemResult::Applied(done) = confirmed else {
            return Ok(confirmed.clone());
        };
        if done.warnings.is_empty() {
            edit.flush_pending()?;
            return apply_item(format, edit, Verb::Add, item, options.unsupported, index)
                .map(ItemResult::Applied);
        }
        let mut next = item.clone();
        for warning in &done.warnings {
            next.props = next
                .props
                .as_ref()
                .and_then(|props| super::warnings::without_refused(format, props, warning));
        }
        reduced = Some(next);
        warnings = done.warnings.to_vec();
    }
    loop {
        let current = reduced.as_ref().unwrap_or(item);
        let command = super::admit(Verb::Add, current, format);
        let refusal = match &command {
            Err(error) => Some(error.clone()),
            Ok(super::BatchOp::Add { parent, node })
                if options.mode == BatchMode::BestEffort
                    || options.unsupported == Unsupported::Warn =>
            {
                edit.rtf_appends()
                    .and_then(|run| run.check_body_add(parent, node).err())
            },
            _ => None,
        };
        if let Some(error) = refusal {
            if options.unsupported == Unsupported::Warn
                && let Some(props) = current.props.as_ref()
                && let Some(rest) = super::warnings::without_refused(format, props, &error)
            {
                warnings.push(error.with_item(index));
                reduced.get_or_insert_with(|| item.clone()).props = Some(rest);
                continue;
            }
            let error = error
                .with_warnings(warnings.into_boxed_slice())
                .with_item(index);
            if options.mode == BatchMode::BestEffort && !super::fatal(&error) {
                return Ok(ItemResult::Failed(error));
            }
            return Err(error);
        }
        let Ok(super::BatchOp::Add { parent, node }) = command else {
            unreachable!("add admission returned a different command");
        };
        // A duplicate fails before the object builder changes. Keep the
        // accepted prefix and its name index for the following commands.
        let path = match edit.coalesce_add(parent, node, index) {
            Err(error)
                if options.mode == BatchMode::BestEffort
                    && error.code() == Code::DuplicateName
                    && bookmark_add(current)
                    && error.item().is_none() =>
            {
                return Ok(ItemResult::Failed(
                    error
                        .with_item(index)
                        .with_warnings(warnings.into_boxed_slice()),
                ));
            },
            result => result?,
        };
        let mut applied = if let Some(path) = path {
            Applied {
                path: Some(Box::new(path)),
                changed: true,
                warnings: Box::default(),
                found: 0,
            }
        } else {
            edit.flush_pending()?;
            apply_item(format, edit, Verb::Add, current, Unsupported::Refuse, index)
                .map_err(|e| e.with_item(index))?
        };
        applied.warnings = warnings.into_boxed_slice();
        return Ok(ItemResult::Applied(applied));
    }
}

pub(super) fn attempt(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &super::Options,
    results: &mut Vec<ItemResult>,
    known: &[best_effort::Known],
) -> Result<usize> {
    edit.isolated(|edit| {
        let mut previous = known.iter().peekable();
        for item in items {
            let index = results.len();
            let confirmed = previous.next_if(|(i, _)| *i == index).map(|(_, v)| v);
            results.push(stage(edit, item, options, index, confirmed)?);
        }
        Ok(())
    })?;
    Ok(items.len())
}

#[test]
fn known_argument_errors_do_not_restart_the_attempt() {
    use crate::batch::{Options, SourceLimits, from_bytes};

    let blank = crate::create(FileFormat::Rtf).unwrap();
    let items = from_bytes(br#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left","listStyle":"bullet"}},
        {"command":"add","parent":"/body"},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left","NuMiD":999}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left","numId":1}}
    ]"#, &SourceLimits::default()).unwrap();
    let options = Options::new().mode(BatchMode::BestEffort);
    let mut results = Vec::new();
    blank
        .edit(|edit| {
            edit.rtf_replay = true;
            attempt(edit, &items, &options, &mut results, &[])
        })
        .unwrap();
    assert!(matches!(&results[1], ItemResult::Failed(e) if e.item() == Some(1)));
    assert!(matches!(&results[2], ItemResult::Failed(e) if e.property_wire() == Some("NuMiD")));
    assert!(matches!(&results[3], ItemResult::Applied(_)));
}
