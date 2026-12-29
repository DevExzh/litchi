//! Move a point or a self-contained text range as one indivisible span.

use super::super::super::{bookmark_groups, escape};
use super::super::{
    Bump, Commit, Edit, Error, InlinePlaces, Package, Source, byte_offsets, delimiters,
    ensure_changed_publication_allowed, source_text, splice_body_ranges,
};

use crate::lexer::{ControlWord, Token};

fn ambiguous() -> Error {
    Error::unsupported_source("moving an RTF bookmark requires an isolated pair around plain text")
}

impl Edit {
    /// Move both markers and their plain text to the start or end of a body paragraph.
    /// A missing run position appends the range.
    ///
    /// # Errors
    /// Refuses ambiguous or unpaired markers, dependent ranges, rich text, invalid
    /// placements and edits outside the configured limits.
    pub fn move_bookmark(
        mut self,
        index: usize,
        paragraph: usize,
        run: Option<usize>,
    ) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(1)?;
        let package = self.source.clone();
        let mut places = InlinePlaces::new(&package)?;
        let place = match run {
            None => places.end(paragraph),
            Some(i) => places.run(paragraph, i),
        }
        .ok_or(Error::DestinationOutOfRange("bookmark destination"))?;
        let (bytes, view) = source_text(&package)?;
        let arena = Bump::new();
        let source = Source::new(&package, &view, &arena)?;
        let (start, end) = bookmark_groups(&source, &package, index)?;
        let end = end.ok_or_else(ambiguous)?;
        let range = start.range.start..end.range.end;
        let at = place.offset();
        if at == range.start || at == range.end {
            return Ok(Commit::new(self.source, package, 1, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        let marks = package.model().bookmarks().bookmarks();
        let mark = marks.get(index).ok_or_else(ambiguous)?;
        let old = mark.position;
        let len = mark.content.len();
        // Word can put either end inside an unrelated formatting group.
        // Only cut a complete plain label, never its neighbours' controls.
        self.charge_replacement(range.len())?;
        let literal = source
            .tokens
            .get(start.close + 1..end.open)
            .is_some_and(|tokens| {
                tokens.iter().all(|token| {
                    matches!(
                        token,
                        Token::Text(_) | Token::Control(ControlWord::Unicode(_) | ControlWord::Tab)
                    )
                })
            });
        let label = view
            .get(start.range.end..end.range.start)
            .ok_or_else(ambiguous)?;
        let text = escape(&mark.content);
        if range.contains(&at)
            || mark.content.chars().any(|c| c.is_control() && c != '\t')
            || !(literal || label == text || label == format!(r"{{\plain\uc1 {text}}}"))
        {
            return Err(ambiguous());
        }
        let destination = if at < range.start {
            place.position
        } else {
            place.position.checked_sub(len).ok_or_else(ambiguous)?
        };
        let before = places
            .count(crate::edit::InlineKind::Bookmark, paragraph, place)
            .ok_or_else(ambiguous)?;
        let moved = before - usize::from(before > index);
        // Map the reader's offsets back to transport bytes before copying
        // the span. A code-page byte need not be valid UTF-8.
        let space = !delimiters(view.as_bytes(), std::slice::from_ref(&range)).is_empty();
        let earlier = at < range.start;
        let mut edits = [
            (range, if space { vec![b' '] } else { Vec::new() }),
            (at..at, Vec::new()),
        ];
        if earlier {
            edits.swap(0, 1);
        }
        if view.len() != bytes.len() {
            byte_offsets(
                &view,
                &mut edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let [first, last] = &mut edits;
        let (cut, insert) = if earlier {
            (last, first)
        } else {
            (first, last)
        };
        insert.1 = bytes.get(cut.0.clone()).ok_or_else(ambiguous)?.to_vec();
        let output = splice_body_ranges(bytes, &edits, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        let after = next.model().bookmarks().bookmarks();
        let kept = marks
            .iter()
            .enumerate()
            .filter_map(|(i, m)| (i != index).then_some(m));
        let others = after
            .iter()
            .enumerate()
            .filter_map(|(i, m)| (i != moved).then_some(m));
        if after.len() != marks.len()
            || !after.get(moved).is_some_and(|m| {
                m.name == mark.name && m.position == destination && m.content == mark.content
            })
            || !kept
                .zip(others)
                .all(|(a, b)| a.name == b.name && a.content == b.content)
            || !without(&package, old, len).eq(without(&next, destination, len))
            || package.paragraph_count() != next.paragraph_count()
            || !package
                .body()
                .paragraphs()
                .zip(next.body().paragraphs())
                .all(|(a, b)| a.format().raw() == b.format().raw())
            || len != 0 && (!plain(&package, old, len) || !plain(&next, destination, len))
        {
            return Err(ambiguous());
        }
        Ok(Commit::new(self.source, next, 1, Vec::new()))
    }
}

fn without(package: &Package, start: usize, len: usize) -> impl Iterator<Item = u8> {
    let b = package.text().as_bytes();
    b.iter()
        .take(start)
        .chain(b.iter().skip(start + len))
        .copied()
}

fn plain(package: &Package, start: usize, len: usize) -> bool {
    let Some(p) = package
        .body()
        .paragraphs()
        .find(|p| p.text_range().contains(&start))
    else {
        return false;
    };
    let mut at = p.text_range().start;
    for run in p.runs() {
        let end = at + run.text().len();
        if end > start
            && at < start + len
            && run.format().raw() != &crate::types::Formatting::default()
        {
            return false;
        }
        at = end;
    }
    at == p.text_range().end && at >= start + len
}
