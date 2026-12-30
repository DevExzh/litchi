//! Reorder body runs by changing only the two selected byte ranges.

use super::{
    Commit, Edit, Error, Package, Position, RunFormatPatch, encoded_run_text_replacement,
    ensure_changed_publication_allowed, run_fields, splice_body_ranges,
};
use crate::opaque::{Anchor, Kind};
use crate::text::{Inline, Paragraph, Run};

/// Where a body run goes in the destination paragraph.
#[derive(Debug, Clone, Copy)]
#[non_exhaustive]
pub enum RunDestination {
    /// A zero-based position after detaching the source run.
    At(Position),
    /// Immediately before a run in the original document.
    Before(Position),
    /// Immediately after a run in the original document.
    After(Position),
    /// After all text and inline objects.
    End,
    /// Exchange text and formatting with this run.
    Swap(Position),
}

fn at(p: Paragraph<'_>, paragraph: usize, run: usize) -> Result<(usize, Run<'_>), Error> {
    p.inlines()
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
}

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
        self.commit_run_reorder(paragraph, from, paragraph, RunDestination::At(to))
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
        self.commit_run_reorder(paragraph, from, paragraph, RunDestination::End)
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
        self.commit_run_reorder(paragraph, left, paragraph, RunDestination::Swap(right))
    }

    /// Move or exchange a run within or between body paragraphs.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::commit_run_move`].
    pub fn commit_run_reorder(
        self,
        paragraph: Position,
        from: Position,
        target: Position,
        destination: RunDestination,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| {
                edit.commit_run_reorder(paragraph, from, target, destination)
            });
        }
        let (paragraph, from, target) = (paragraph.get(), from.get(), target.get());
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(1)?;
        let source = &self.source;
        let body = |position| {
            source
                .body()
                .paragraphs()
                .nth(position)
                .ok_or(Error::ParagraphOutOfRange {
                    position,
                    count: source.paragraph_count(),
                })
        };
        let p = body(paragraph)?;
        let same = paragraph == target;
        let q = if same { p } else { body(target)? };
        let (i, first) = at(p, paragraph, from)?;
        let count = q.runs().count();
        let swap = matches!(destination, RunDestination::Swap(_));
        let after = matches!(destination, RunDestination::After(_));
        let (to, end) = match destination {
            RunDestination::End => (count.saturating_sub(1), true),
            RunDestination::At(slot) if !same && slot.get() == count => {
                (count.saturating_sub(1), true)
            },
            RunDestination::After(anchor) | RunDestination::Before(anchor) if same => {
                at(q, target, anchor.get())?;
                let slot = anchor.get() + usize::from(after);
                (slot - usize::from(from < slot), false)
            },
            RunDestination::At(n)
            | RunDestination::After(n)
            | RunDestination::Before(n)
            | RunDestination::Swap(n) => (n.get(), false),
        };
        let second = if end && count == 0 {
            None
        } else {
            Some(at(q, target, to)?)
        };
        if (same && !end && from == to)
            || (swap
                && second.is_some_and(|(_, r)| first.text() == r.text() && first.same_format(r)))
        {
            return Ok(Commit::new(source.clone(), self.source, 1, Vec::new()));
        }
        let mut marks = Vec::new();
        let map = run_fields::sources(source, false, (end || !same).then_some(&mut marks))?;
        let offset = map.partition_point(|r| r.paragraph < target);
        let at_mark = end && (count == 0 || map.get(offset + to).is_some_and(|r| r.trailing));
        if same && from == to && !at_mark {
            return Ok(Commit::new(source.clone(), self.source, 1, Vec::new()));
        }
        ensure_changed_publication_allowed(source)?;
        // A text range belongs to its marked content. Moving just one
        // endpoint's run through the mark would change what it describes.
        let start = |p, n| {
            run_fields::positions(p)
                .nth(n)
                .map(|v| v.0)
                .ok_or(Error::PatchConflict)
        };
        let (a, b) = (
            start(p, from)?,
            if at_mark {
                q.text_range().end
            } else {
                start(q, to)?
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
        if !same {
            if p.format().raw().paragraph_style.unwrap_or(0)
                != q.format().raw().paragraph_style.unwrap_or(0)
            {
                return Err(Error::unsupported_source(
                    "the runs inherit different paragraph styles, choose paragraphs with the same style",
                ));
            }
            // A destination is self-contained. An unknown formatting control
            // before either endpoint can change what the following text inherits.
            // Word's \noqfpromote is a document option before the style sheet.
            if source.opaque().iter().any(|node| {
                matches!(node.anchor(), Anchor::Body(pos)
                    if (p.text_range().start..=a).contains(&pos)
                        || (q.text_range().start..=b).contains(&pos))
                    && node.kind() == Kind::ControlWord
                    && !super::producer_paragraphs::is_document_level(node.source())
                    && node.source().trim_ascii_end() != br"\noqfpromote"
            }) {
                return Err(Error::unsupported_source(
                    "an unknown RTF control may format a selected run, choose runs with independent formatting",
                ));
            }
        }
        self.admit_replacement(
            first.text().len()
                + if swap {
                    second.map_or(0, |(_, r)| r.text().len())
                } else {
                    0
                },
        )?;
        let range = |paragraph, run: usize| {
            let offset = map.partition_point(|r| r.paragraph < paragraph);
            let selected = map
                .get(offset + run)
                .filter(|r| r.paragraph == paragraph && r.run == run)
                .ok_or(Error::PatchConflict)?;
            selected.protection.check(true)?;
            Ok::<_, Error>(selected.source.clone())
        };
        let left = range(paragraph, from)?;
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
            let format = run.format().raw();
            let neighbor = context.format().raw();
            // A direction change swaps Word's two sets of character
            // properties. Reapply both rather than inheriting the old pair.
            if ids(format) != ids(neighbor)
                || (format.direction != neighbor.direction
                    && format.direction.is_some()
                    && format.complex_script == Some(false))
            {
                return exact(run);
            }
            let patch = RunFormatPatch::changed_from(
                RunFormatPatch::from_run(context),
                RunFormatPatch::from_run(run),
            );
            if !same {
                let mut projected = *context.format().raw();
                patch.apply_to(&mut projected);
                if projected != *run.format().raw() {
                    return exact(run);
                }
            }
            encoded_run_text_replacement(run.text(), patch, source.limits())
        };
        let mut expected = p.inlines().collect::<Vec<_>>();
        let mut other = if same {
            Vec::new()
        } else {
            q.inlines().collect()
        };
        let mut changes = if swap {
            let (j, second) = second.ok_or(Error::PatchConflict)?;
            if same {
                expected.swap(i, j);
            } else {
                std::mem::swap(
                    expected.get_mut(i).ok_or(Error::PatchConflict)?,
                    other.get_mut(j).ok_or(Error::PatchConflict)?,
                );
            }
            vec![
                (left, encode(second, first)?),
                (range(target, to)?, encode(first, second)?),
            ]
        } else {
            let moved = expected.remove(i);
            let dest = if same { &mut expected } else { &mut other };
            let (offset, data) = if at_mark {
                dest.push(moved);
                (
                    *marks.get(target).ok_or(Error::PatchConflict)?,
                    exact(first)?,
                )
            } else {
                let (j, second) = second.ok_or(Error::PatchConflict)?;
                let right = range(target, to)?;
                let behind = if same { i < j } else { after || end };
                dest.insert(j + usize::from(!same && behind), moved);
                (
                    if behind { right.end } else { right.start },
                    encode(first, second)?,
                )
            };
            // Keep the old neighbors separate. An implicit last paragraph
            // needs a mark of its own once it has no text left.
            let mut edits = vec![(left, b"{}".to_vec()), (offset..offset, data)];
            if !same
                && expected.is_empty()
                && paragraph + 1 == source.paragraph_count()
                && !source.text().ends_with('\n')
            {
                let mark = *marks.get(paragraph).ok_or(Error::PatchConflict)?;
                edits.push((mark..mark, br"\par".to_vec()));
            }
            edits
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
            && (same
                || (source.opaque().len() == next.opaque().len()
                    && source
                        .opaque()
                        .iter()
                        .zip(next.opaque())
                        .all(|(a, b)| a.kind() == b.kind() && a.source() == b.source())
                    && source.pictures().len() == next.pictures().len()
                    && source.notes().len() == next.notes().len()
                    && source.model().bookmarks().bookmarks().len()
                        == next.model().bookmarks().bookmarks().len()
                    && source.annotations().len() == next.annotations().len()))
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
                    } else if n == target {
                        other.iter().copied().all(&mut matches)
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
