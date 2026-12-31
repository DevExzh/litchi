//! Cached labels depend on the order of the items of their list. Word
//! generates them from the override when no fallback group is present.

use super::{Error, Package, Slot, scope::History};
use std::collections::{HashMap, HashSet};

pub(super) fn opens_marker(bytes: &[u8]) -> bool {
    bytes
        .trim_ascii_start()
        .strip_prefix(b"{")
        .is_some_and(|after| {
            matches!(
                super::control_name(after.trim_ascii_start()),
                b"listtext" | b"pntext"
            )
        })
}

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
    if new.list_overrides().is_empty() {
        return Ok(new);
    }
    let bytes = new.source_bytes().ok_or(Error::PatchConflict)?;
    // Use the same byte-preserving syntax view as the paragraph cut.
    let view = super::syntax(bytes);
    let input = view.as_ref();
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
    let ranges = super::segment_tokens(&new, input, super::Cut::Inline, &tokens, &spans)?.ranges;
    let mut history = History::default();
    let mut edits = Vec::new();
    for ((p, slot), range) in new.body().paragraphs().zip(order).zip(ranges) {
        let Some(counter) = p.format().list_override().and_then(|id| lists.get_mut(&id)) else {
            continue;
        };
        counter.after += 1;
        counter.dirty |=
            !matches!(slot,Slot::Source(i) if prior.get(*i)==Some(&Some(counter.after)));
        if counter.dirty {
            for marker in history.locate(bytes, &tokens, &spans, range)?.list_text {
                edits.push((marker, Vec::new()));
            }
        }
    }
    if edits.is_empty() {
        return Ok(new);
    }
    let output = crate::edit::splice_body_ranges(bytes, &edits, new.limits())?;
    Ok(Package::from_bytes_with_options(&output, new.options())?)
}

impl crate::edit::Edit {
    /// Remove paragraph ranks in reverse order from a formatted list document.
    /// Each rank addresses the survivors of the previous removals, so a
    /// repeated rank selects the next paragraph at that position.
    ///
    /// # Errors
    /// Refuses incomplete paragraph segments, mixed edits, unknown content
    /// inside a removed paragraph and any change to the surviving content.
    pub fn commit_numbered_removals(
        self,
        positions: &[usize],
    ) -> Result<crate::edit::Commit, Error> {
        self.ensure_lifecycle_room_for(positions.len())?;
        if positions.is_empty() || !positions.is_sorted() {
            return Err(Error::PatchConflict);
        }
        let options = self.options();
        let base = self.source.clone();
        match self.splice_numbered_removals(positions) {
            // A removed paragraph can have supplied the controls inherited by
            // a survivor. The individual editor restores them at that boundary.
            Err(Error::Refused(_)) if positions.len() > 1 => {
                let mut current = base.clone();
                for (index, &position) in positions.iter().enumerate().rev() {
                    let mut edit = current.edit_with_options(options);
                    edit.remove_paragraph(litchi_core::Position::new(position))
                        .map_err(|e| e.at_update(index))?;
                    current = edit
                        .commit()
                        .map_err(|e| e.at_update(index))?
                        .into_parts()
                        .0;
                }
                Ok(crate::edit::Commit::new(
                    base,
                    current,
                    positions.len(),
                    Vec::new(),
                ))
            },
            result => result,
        }
    }

    fn splice_numbered_removals(self, positions: &[usize]) -> Result<crate::edit::Commit, Error> {
        let source = self.source;
        crate::edit::ensure_changed_publication_allowed(&source)?;
        let (bytes, cut) = super::paragraph_segments(&source)?;
        if !cut.unknown.is_empty() {
            // Validate in command order. As ranks never increase, only
            // the next survivor at the requested rank needs updating.
            let mut next: Vec<_> = (0..=cut.ranges.len()).collect();
            for (item, &rank) in positions.iter().enumerate().rev() {
                let i = *next.get(rank).ok_or(Error::PatchConflict)?;
                let range = cut.ranges.get(i).ok_or(Error::PatchConflict)?;
                let start = cut.unknown.partition_point(|&at| at < range.start);
                if cut.unknown.get(start).is_some_and(|at| range.contains(at)) {
                    return Err(Error::unsupported_source(
                        "the removed paragraph contains unknown controls",
                    )
                    .at_update(item));
                }
                let survivor = *next.get(i + 1).ok_or(Error::PatchConflict)?;
                *next.get_mut(rank).ok_or(Error::PatchConflict)? = survivor;
            }
        }
        let mut removed = positions.iter().peekable();
        let mut order = Vec::new();
        let mut edits = Vec::new();
        for (i, range) in cut.ranges.into_iter().enumerate() {
            // Resolve equal ranks to consecutive unselected source slots.
            if removed.next_if(|&&n| n <= i).is_some() {
                edits.push((range, Vec::new()));
            } else {
                order.push(Slot::Source(i));
            }
        }
        if removed.next().is_some() {
            return Err(Error::PatchConflict);
        }
        let output = crate::edit::splice_body_ranges(&bytes, &edits, source.limits())?;
        let next = Package::from_bytes_with_options(&output, source.options())?;
        let next = after_structure(&source, next, &order)?;
        super::verify(&source, &next, &order, None)?;
        Ok(crate::edit::Commit::new(
            source,
            next,
            positions.len(),
            Vec::new(),
        ))
    }
}

// Fallback labels are cached text. After changing a definition or counter,
// leave Word to generate the label for just the affected sequences.
pub(in crate::edit) fn obsolete(
    doc: &Package,
    input: &str,
    tokens: &[super::Token<'_>],
    spans: &[std::ops::Range<usize>],
    affected: &HashSet<i32>,
) -> Result<Vec<std::ops::Range<usize>>, Error> {
    let ranges = super::segment_tokens(doc, input, super::Cut::Inline, tokens, spans)?.ranges;
    let mut history = History::default();
    let mut result = Vec::new();
    for (p, range) in doc.body().paragraphs().zip(ranges) {
        if p.format()
            .list_override()
            .is_some_and(|id| affected.contains(&id))
        {
            result.extend(
                history
                    .locate(input.as_bytes(), tokens, spans, range)?
                    .list_text,
            );
        }
    }
    Ok(result)
}
