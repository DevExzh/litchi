//! Remove only the selected tracking controls and discarded text tokens.
mod rows;

use super::{
    Commit, Edit, Error, Package, TableChange, TableTarget, byte_offsets,
    ensure_changed_publication_allowed, marks::inline::delimiters, run_transport,
    splice_body_ranges,
};
use crate::lexer::{ControlWord as C, Lexer, Token};
use crate::review::{
    RevisionKind as Kind,
    changes::{Detail, Role, Tracking},
};

type Splices = Vec<(std::ops::Range<usize>, Vec<u8>)>;

const fn keeps_text(kind: Kind, accept: bool) -> bool {
    matches!(kind, Kind::FormatChange) || accept == matches!(kind, Kind::Insertion | Kind::MovedTo)
}

/// How to resolve a tracked change.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ReviewAction {
    /// Keep insertions and the new formatting.
    Accept,
    /// Keep deletions and restore the saved formatting.
    Reject,
}

impl Edit {
    /// Review zero-based indices in [source order](Package::tracked_changes).
    /// Either side of a named move selects both locations.
    ///
    /// # Errors
    /// Returns an error on invalid indices, protection, overlapping changes,
    /// missing previous formatting, limit violations or a failed reparse.
    pub fn review_changes(
        mut self,
        indices: &[usize],
        action: ReviewAction,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| edit.review_changes(indices, action));
        }
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        let package = self.source.clone();
        ensure_changed_publication_allowed(&package)?;
        let tracking = package
            .model()
            .text_provenance()
            .tracking
            .as_deref()
            .ok_or(Error::DestinationOutOfRange("revision"))?;
        let changes = package.tracked_changes()?;
        let mut selected = vec![false; changes.len()];
        let mut moves = std::collections::HashSet::new();
        for &index in indices {
            *selected
                .get_mut(index)
                .ok_or(Error::DestinationOutOfRange("revision"))? = true;
            if let Some(tag) = changes.get(index).and_then(|r| r.move_tag()) {
                moves.insert(tag);
            }
        }
        let accept = action == ReviewAction::Accept;
        let mut count = 0;
        for (index, (select, change)) in selected.iter_mut().zip(changes).enumerate() {
            *select |= change.move_tag().is_some_and(|t| moves.contains(t));
            if !*select {
                continue;
            }
            if change.different_copy {
                return Err(Error::unsupported_source(
                    "the text box and its fallback differ. Reconcile the copies in Word",
                )
                .at_update(index));
            }
            if change.overlap {
                return Err(
                    Error::unsupported_source("review overlapping RTF revisions in Word")
                        .at_update(index),
                );
            }
            if change.kind == Kind::FormatChange
                && !accept
                && !matches!(change.detail.as_deref(), Some(Detail::Previous(_)))
            {
                return Err(Error::unsupported_source(
                    "the previous RTF formatting is missing or incomplete. Review it in Word",
                )
                .at_update(index));
            }
            count += 1;
        }
        if let Some(index) = tracking.open_move
            && selected.get(index) == Some(&true)
        {
            return Err(Error::unsupported_source(
                "the RTF move has no matching end marker. Review it in Word",
            )
            .at_update(index));
        }
        self.ensure_operation_room_for(count)?;
        let bytes = package.source_bytes().ok_or(Error::PatchConflict)?;
        let mut edits = Splices::new();
        for part in &tracking.parts {
            if selected.get(part.owner as usize) != Some(&true) {
                continue;
            }
            let change = changes
                .get(part.owner as usize)
                .ok_or(Error::PatchConflict)?;
            let mut replacement = Vec::new();
            match part.role {
                Role::Text | Role::Container if keeps_text(change.kind, accept) => continue,
                Role::Drawing => continue,
                Role::Container => {
                    // The container closes after all its editable parts.
                    // Discard the whole group instead of editing its contents.
                    while edits
                        .last()
                        .is_some_and(|(range, _)| range.start >= part.bytes.start)
                    {
                        edits.pop();
                    }
                },
                Role::Previous if !accept => {
                    let Some(Detail::Previous(old)) = change.detail.as_deref() else {
                        return Err(Error::PatchConflict);
                    };
                    replacement.clone_from(old);
                    if !replacement.is_empty() && !replacement.ends_with(b" ") {
                        replacement.push(b' ');
                    }
                    self.charge_replacement(replacement.len())?;
                },
                _ => {},
            }
            edits.push((part.bytes.clone(), replacement));
        }
        let view = run_transport(bytes)?;
        let discarded: Vec<_> = selected
            .iter()
            .zip(changes)
            .map(|(selected, change)| *selected && !keeps_text(change.kind, accept))
            .collect();
        let mut rows = Vec::new();
        if discarded.contains(&true) {
            let input = match &view {
                Some(view) => view,
                None => std::str::from_utf8(bytes).map_err(|_| Error::PatchConflict)?,
            };
            check_discarded(&package, input, tracking, &discarded, &mut rows, &mut edits)?;
        }
        if let Some(view) = &view {
            byte_offsets(
                view,
                &mut edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let removed: Vec<_> = edits.iter().map(|(r, _)| r.clone()).collect();
        for i in delimiters(bytes, &removed) {
            if let Some((_, data)) = edits.get_mut(i)
                && data.is_empty()
            {
                data.push(b' ');
            }
        }
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let mut next = Package::from_owned_bytes_with_options(output, package.options())?;
        if !rows.is_empty() {
            next = remove_rows(&package, next, &rows)?;
        }
        let mut remaining = next.tracked_changes()?.iter();
        if remaining.len() > changes.len() - count
            && let Some(index) = changes
                .iter()
                .zip(&selected)
                .position(|(c, selected)| c.hidden_note && *selected)
        {
            return Err(Error::unsupported_source(
                "restoring this note would expose more revisions. Review the reference and note together in Word",
            ).at_update(index));
        }
        for (index, (change, selected)) in changes.iter().zip(selected).enumerate() {
            if !selected && remaining.next() != Some(change) {
                return Err(Error::unsupported_source(
                    "the edit would change another RTF revision. Review these changes in Word",
                )
                .at_update(index));
            }
        }
        if remaining.next().is_some() {
            return Err(Error::unsupported_source(
                "the edit would change another RTF revision. Review these changes in Word",
            ));
        }
        Ok(Commit::new(self.source, next, count, Vec::new()))
    }
}

/// Destinations that hold content of their own. Removing the text beside
/// them and the revision mark would turn them into ordinary content.
const OBJECTS: &[&str] = &[
    "annotation",
    "do",
    "field",
    "footnote",
    "mmath",
    "nonshppict",
    "object",
    "pict",
    "shp",
    "shpgrp",
    "shppict",
];

/// Follow the scope of each discarded change through the source once.
fn check_discarded(
    package: &Package,
    input: &str,
    tracking: &Tracking,
    discarded: &[bool],
    rows: &mut Vec<(usize, usize, usize)>,
    edits: &mut Splices,
) -> Result<(), Error> {
    let arena = bumpalo::Bump::new();
    let mut lexer = Lexer::new_with_limits(input, &arena, package.limits())
        .for_document(package.options().leniency_value());
    let (tokens, spans) = lexer.tokenize_with_spans()?;
    let mut marks: Vec<_> = tracking
        .parts
        .iter()
        .filter(|part| {
            part.role == Role::Mark
                && input
                    .get(part.bytes.clone())
                    .is_some_and(|word| !word.starts_with('{'))
        })
        .map(|part| (part.bytes.start, part.owner as usize))
        .collect();
    marks.sort_unstable();
    let mut marks = marks.into_iter().peekable();
    let mut drawings = tracking
        .parts
        .iter()
        .filter(|p| p.role == Role::Drawing)
        .peekable();
    let (mut stack, mut inside, mut found) = (Vec::new(), None, Vec::new());
    // An object captured as one range goes with its run, including any
    // picture or table in the cached result. Only uncovered destinations
    // need the independent-content check below.
    let mut removed = tracking
        .parts
        .iter()
        .filter(|p| {
            tracking.last_object != 0
                && p.role == Role::Text
                && discarded.get(p.owner as usize) == Some(&true)
        })
        .peekable();
    for (i, (token, span)) in tokens.iter().zip(&spans).enumerate() {
        while removed.next_if(|p| p.bytes.end <= span.start).is_some() {}
        if removed
            .peek()
            .is_some_and(|p| p.bytes.contains(&span.start))
        {
            continue;
        }
        while let Some((_, owner)) = marks.next_if(|(at, _)| *at <= span.start) {
            inside = (discarded.get(owner) == Some(&true)).then_some(owner);
        }
        match token {
            Token::OpenBrace => {
                stack.push(inside);
                if drawings.next_if(|p| p.bytes.start == span.start).is_some() {
                    inside = None;
                }
                let next = i
                    + 1
                    + usize::from(matches!(
                        tokens.get(i + 1),
                        Some(Token::Control(C::IgnorableDestination))
                    ));
                if let Some(index) = inside
                    && let Some(word) = spans.get(next).and_then(|s| input.get(s.clone()))
                    && let Some(word) = word.trim_ascii().strip_prefix('\\')
                    && OBJECTS.binary_search(&word).is_ok()
                {
                    return Err(Error::unsupported_source(
                        "the change to discard contains a field, picture, equation, note or comment. Review it in Word",
                    ).at_update(index));
                }
            },
            Token::CloseBrace => inside = stack.pop().unwrap_or_default(),
            Token::Control(C::TableRow | C::NestedTableRow(_)) => {
                if let Some(owner) = inside {
                    found.push((i, owner));
                }
            },
            _ => {},
        }
    }
    let mut ends = found.iter().peekable();
    for &(key @ (at, owner), (table, row)) in &tracking.rows {
        if discarded.get(owner) == Some(&true) {
            while ends.next_if(|(i, _)| *i < at).is_some() {}
            if ends.next() != Some(&key) {
                return Err(rows::unclear().at_update(owner));
            }
            rows.push((table, row, owner));
        }
    }
    if found.len() != rows.len()
        || rows.iter().any(|&(t, r, _)| {
            package
                .tables()
                .get(t)
                .and_then(|table| table.rows().get(r))
                .is_some_and(|row| row.cells().iter().any(|c| c.merge() != Default::default()))
        })
    {
        rows::discard(input, &tokens, &spans, &found, edits)?;
        rows.clear();
    }
    Ok(())
}

/// Discarding a tracked row removes the row itself, as in Word. Without
/// this step an empty row would remain and nothing would mark it.
fn remove_rows(
    before: &Package,
    after: Package,
    rows: &[(usize, usize, usize)],
) -> Result<Package, Error> {
    let locate = |error: Error| {
        if let [(.., index)] = rows
            && matches!(error, Error::Refused(_))
        {
            error.at_update(*index)
        } else {
            error
        }
    };
    let counts = |p: &Package| p.tables().iter().map(|t| t.row_count()).collect::<Vec<_>>();
    let totals = counts(before);
    if totals != counts(&after) {
        return Err(locate(Error::unsupported_source(
            "the change removes table rows and joins two tables. Review it in Word",
        )));
    }
    let targets: Vec<_> = rows
        .chunk_by(|a, b| a.0 == b.0)
        .flat_map(|group| {
            let whole = group
                .first()
                .filter(|(t, ..)| totals.get(*t) == Some(&group.len()));
            let rows = if whole.is_some() { &[][..] } else { group };
            whole
                .map(|&(t, ..)| TableTarget::Table(t))
                .into_iter()
                .chain(rows.iter().map(|&(t, r, _)| TableTarget::Row(t, r)))
        })
        .collect();
    Ok(after
        .edit()
        .commit_table_change(TableChange::Remove(&targets))
        .map_err(locate)?
        .into_package())
}
