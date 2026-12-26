//! Cached labels depend on the order of the items of their list. Word
//! generates them from the override when no fallback group is present.

use super::{Error, Package, Slot, scope::History};
use std::collections::{HashMap, HashSet};

#[derive(Default)]
pub(super) struct Counter {
    before: usize,
    after: usize,
    pub(super) dirty: bool,
}

pub(super) fn counters(doc: &Package, input: &str) -> HashMap<i32, Counter> {
    let mut counters = HashMap::new();
    if !doc.list_overrides().is_empty()
        && (input.contains(r"\listtext") || input.contains(r"\pntext"))
    {
        // The only label on an unresolved list is its stored fallback.
        let definitions: HashSet<_> = doc.lists().iter().map(|l| l.id).collect();
        for entry in doc.list_overrides() {
            if definitions.contains(&entry.list_id) {
                counters.insert(entry.index, Counter::default());
            }
        }
    }
    counters
}

/// Once a list's item order changes, later levels can also have different
/// counters. Unrelated lists and all labels before that point stay intact.
pub(super) fn after_structure(
    old: &Package,
    new: Package,
    order: &[Slot<'_>],
) -> Result<Package, Error> {
    let bytes = new.source_bytes().ok_or(Error::PatchConflict)?;
    let input = std::str::from_utf8(bytes).map_err(|_| Error::PatchConflict)?;
    let mut lists = counters(&new, input);
    if lists.is_empty() {
        return Ok(new);
    }
    let prior: Vec<_> = old
        .body()
        .paragraphs()
        .map(|p| {
            let list = lists.get_mut(&p.format().list_override()?)?;
            list.before += 1;
            Some(list.before)
        })
        .collect();
    let arena = super::Bump::new();
    let mut lexer = super::Lexer::new_with_limits(input, &arena, new.limits())
        .for_document(new.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let ranges = super::segment_tokens(&new, input, true, &tokens, &spans)?.ranges;
    let mut history = History::default();
    let mut edits = Vec::new();
    for ((p, slot), range) in new.body().paragraphs().zip(order).zip(ranges) {
        let Some(counter) = p.format().list_override().and_then(|id| lists.get_mut(&id)) else {
            continue;
        };
        counter.after += 1;
        counter.dirty |=
            !matches!(slot,Slot::Source(i) if prior.get(*i)==Some(&Some(counter.after)));
        if counter.dirty
            && let Some(marker) = history.locate(bytes, &tokens, &spans, range)?.list_text
        {
            edits.push((marker, Vec::new()));
        }
    }
    if edits.is_empty() {
        return Ok(new);
    }
    let output = crate::edit::splice_body_ranges(bytes, &edits, new.limits())?;
    Ok(Package::from_bytes_with_options(&output, new.options())?)
}
