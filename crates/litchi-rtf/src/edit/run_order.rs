//! Reorder body runs by changing only the two selected byte ranges.

use super::{
    Commit, Edit, Error, Package, Position, RunFormatPatch, encoded_run_text_replacement,
    ensure_changed_publication_allowed, run_fields, splice_body_ranges,
};
use crate::text::{Inline, Run};

impl Edit {
    /// Move a run to its final zero-based position within a body paragraph.
    ///
    /// # Errors
    /// Refuses invalid positions, other staged operations, protected text,
    /// ambiguous boundaries and changes to unrelated formatting.
    pub fn commit_run_move(
        self,
        paragraph: Position,
        from: Position,
        to: Position,
    ) -> Result<Commit, Error> {
        self.reorder(paragraph.get(), from.get(), Some(to.get()), false)
    }

    /// Move a run to the end of its paragraph, after any inline objects.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::commit_run_move`].
    pub fn commit_run_move_to_end(
        self,
        paragraph: Position,
        from: Position,
    ) -> Result<Commit, Error> {
        self.reorder(paragraph.get(), from.get(), None, false)
    }

    /// Exchange two runs of one body paragraph, including their formatting.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::commit_run_move`].
    pub fn commit_run_swap(
        self,
        paragraph: Position,
        left: Position,
        right: Position,
    ) -> Result<Commit, Error> {
        self.reorder(paragraph.get(), left.get(), Some(right.get()), true)
    }

    fn reorder(
        self,
        paragraph: usize,
        from: usize,
        to: Option<usize>,
        swap: bool,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| edit.reorder(paragraph, from, to, swap));
        }
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(1)?;
        let source = &self.source;
        let p = source
            .body()
            .paragraphs()
            .nth(paragraph)
            .ok_or(Error::ParagraphOutOfRange {
                position: paragraph,
                count: source.paragraph_count(),
            })?;
        let mut expected = p.inlines().collect::<Vec<_>>();
        let at = |run| {
            expected
                .iter()
                .copied()
                .enumerate()
                .filter_map(|(index, inline)| match inline {
                    Inline::Text(r) => Some((index, r)),
                    Inline::Break(_) => None,
                })
                .nth(run)
                .ok_or_else(|| Error::RunOutOfRange {
                    paragraph,
                    run,
                    count: p.runs().count(),
                })
        };
        let (i, first) = at(from)?;
        let end = to.is_none();
        let to = to.unwrap_or_else(|| p.runs().count().saturating_sub(1));
        let (j, second) = at(to)?;
        if (!end && i == j) || (swap && first.text() == second.text() && first.same_format(second))
        {
            return Ok(Commit::new(source.clone(), self.source, 1, Vec::new()));
        }
        let mut marks = Vec::new();
        let map = run_fields::sources(source, false, end.then_some(&mut marks))?;
        let offset = map.partition_point(|r| r.paragraph < paragraph);
        let at_mark = end && map.get(offset + to).is_some_and(|r| r.trailing);
        if i == j && !at_mark {
            return Ok(Commit::new(source.clone(), self.source, 1, Vec::new()));
        }
        ensure_changed_publication_allowed(source)?;
        // A text range belongs to its marked content. Moving just one
        // endpoint's run through the mark would change what it describes.
        let start = |n| {
            run_fields::positions(p)
                .nth(n)
                .map(|v| v.0)
                .ok_or(Error::PatchConflict)
        };
        let (a, b) = (
            start(from)?,
            if at_mark {
                p.text_range().end
            } else {
                start(to)?
            },
        );
        let crosses = |range: std::ops::Range<usize>| range.contains(&a) != range.contains(&b);
        if source
            .model()
            .bookmarks()
            .bookmarks()
            .iter()
            .any(|m| crosses(m.position..m.position + m.content.len()))
            || source
                .annotations()
                .iter()
                .any(|m| crosses(m.position..m.range_end))
        {
            return Err(Error::unsupported_source(
                "choose runs inside the same bookmark and comment ranges",
            ));
        }
        self.admit_replacement(first.text().len() + if swap { second.text().len() } else { 0 })?;
        let range = |run: usize| {
            map.get(offset + run)
                .filter(|r| r.paragraph == paragraph && r.run == run && !r.detached_result)
                .map(|r| r.source.clone())
                .ok_or(Error::unsupported_source(
                    "choose a body run outside a detached field result",
                ))
        };
        let left = range(from)?;
        let right = range(to)?;
        let exact = |run: Run<'_>| {
            super::encoded_run_insertion(
                run.text(),
                RunFormatPatch::new(),
                false,
                Some(run.format().raw()),
                source.limits(),
            )
        };
        let encode = |run: Run<'_>, context: Run<'_>| {
            let ids = |f: &crate::Formatting| (f.insert_rsid, f.delete_rsid, f.char_style_rsid);
            if ids(run.format().raw()) != ids(context.format().raw()) {
                return exact(run);
            }
            let patch = RunFormatPatch::changed_from(
                RunFormatPatch::from_run(context),
                RunFormatPatch::from_run(run),
            );
            encoded_run_text_replacement(run.text(), patch, source.limits())
        };
        let mut changes = if swap {
            expected.swap(i, j);
            [
                (left, encode(second, first)?),
                (right, encode(first, second)?),
            ]
        } else if at_mark {
            let dest = *marks.get(paragraph).ok_or(Error::PatchConflict)?;
            let moved = expected.remove(i);
            expected.push(moved);
            let data = exact(first)?;
            [(left, b"{}".to_vec()), (dest..dest, data)]
        } else {
            // The insertion restores the adjacent run's state. An empty
            // group keeps the old neighbors separate.
            let dest = if i < j { right.end } else { right.start };
            let moved = expected.remove(i);
            expected.insert(j, moved);
            [(left, b"{}".to_vec()), (dest..dest, encode(first, second)?)]
        };
        changes.sort_unstable_by_key(|(span, _)| span.start);
        let bytes = splice_body_ranges(
            source.source_bytes().ok_or(Error::PatchConflict)?,
            &changes,
            source.limits(),
        )?;
        let next = Package::from_bytes_with_options(&bytes, source.options())
            .map_err(run_fields::uneditable)?;
        run_fields::verify(source, &next)?;
        let same = source.paragraph_count() == next.paragraph_count()
            && source
                .body()
                .paragraphs()
                .zip(next.body().paragraphs())
                .enumerate()
                .all(|(n, (old, new))| {
                    if old.format().raw() != new.format().raw() {
                        return false;
                    }
                    let mut actual = new.inlines();
                    let mut matches = |item| match (item, actual.next()) {
                        (Inline::Break(a), Some(Inline::Break(b))) => a == b,
                        (Inline::Text(a), Some(Inline::Text(b))) => {
                            a.text() == b.text() && a.same_format(b)
                        },
                        _ => false,
                    };
                    let ok = if n == paragraph {
                        expected.iter().copied().all(&mut matches)
                    } else {
                        old.inlines().all(&mut matches)
                    };
                    ok && actual.next().is_none()
                });
        if !same {
            return Err(Error::unsupported_source(
                "the RTF runs inherit different formatting or boundaries here, choose runs with independent formatting",
            ));
        }
        Ok(Commit::new(self.source, next, 1, Vec::new()))
    }
}
